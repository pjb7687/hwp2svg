import { cellMarginHu } from '../renderer/svg-utils.js';
import { localName, children, find, findChild, hwpxTextOf } from '../renderer/svg-utils.js';
import { findDirectTables, findDirectCells } from '../renderer/svg-table.js';
import { mapPuaStringToUnicode } from '../hwp/hwp-section.js';
import { HP_NS, BLOCK_TAGS as BLOCK_LIST, TRANSPARENT_TAGS, SKIPPED_TAGS, type HwpxBlockLines, type HwpxBlockStyle, type HwpxMeasurement } from './line-layout.js';

// Carrying an edited HTML document back into the OWPML it was rendered from.
//
// renderToHtml leaves no back-reference in its output, so the edit is carried back by structure. The document is
// read twice into the same shape — a list of blocks, where a block is either a run of text the HTML renderer
// emits as one <p> or one table — once from the section DOM and once from the edited HTML. Tables, rows and
// cells anchor the alignment; inside a cell paragraphs are matched by text, so a paragraph may be changed,
// split, joined or deleted.
//
// Nothing is carried silently. Everything the OWPML cannot take comes back in `gaps`, for the caller to put in
// front of whoever is about to send the document on.

/** A piece of the edited HTML that the OWPML does not hold. Reported, never dropped quietly. */
export interface HwpxGap {
  kind: 'image' | 'table' | 'paragraph' | 'structure' | 'layout';
  where: string;
  detail: string;
}

/** What carrying the edit across changed, and what it could not. */
export interface HwpxApplied {
  changed: number;
  added: number;
  removed: number;
  tablesRemoved: number;
  /** Pictures the edit added that were written into the document. */
  pictures: number;
  /** Table rows the edit added, made from a row of the same cells, and rows it removed. */
  rowsAdded: number;
  rowsRemoved: number;
  /** Tables the edit added, made from a table of the same grid. */
  tablesAdded: number;
  /** Cells whose height or inner margins the edit changed. */
  cellsResized: number;
  /** Page breaks the edit put before a paragraph or took away. */
  pageBreaks: number;
  /**
   * Tables laid out as a character that the edit made too long for the page they start on, released from the
   * line so 한글 splits them across pages as the HTML does.
   */
  tablesReleased: number;
  /** Paragraphs that took the edit's formatting: another character shape for some of their text, or another paragraph shape. */
  formatted: number;
}

/** A picture the edited HTML carries, as the HTML described it. */
export interface HtmlPicture {
  /** Its `src`, which must be a data: URI: nothing is fetched to build a document. */
  src: string;
  /** Its drawn size in HWPUNIT, from the style the HTML gives it, or 0 when it states none. */
  width: number;
  height: number;
  /** The size the browser drew it at, in HWPUNIT, when the document was measured: what stands when the style
   * gives no exact size (a percentage, or none at all). */
  drawn?: { width: number; height: number };
  /** Its <img>, so a measurement can be matched to it. */
  el?: Element;
}

/** A run of text the HTML renderer emits as one <p>, or one table. Containers nest: section → table → cell. */
export type Block = ParaBlock | TableBlock;
/** `pictures` is set when the block was read from HTML; the OWPML side has its pictures in the document. */
export interface ParaBlock {
  kind: 'para';
  text: string;
  images: number;
  pictures?: HtmlPicture[];
  el?: Element;
  style?: HwpxBlockStyle;
  /** Where the browser laid it out, when the document was measured. */
  measured?: HwpxBlockLines;
  breakBefore?: boolean;
}
export interface TableBlock {
  kind: 'table';
  rows: Cell[][];
  caption: Block[] | null;
  breakBefore?: boolean;
  /** Where the browser laid it out in the document's flow, for a table of the flow itself when it was measured. */
  box?: { top: number; height: number };
}
interface Cell { colSpan: number; rowSpan: number; blocks: Block[]; el?: Element }

/** The OWPML side keeps the elements each block was read from, so a change can be written back into them. */
export interface OwpParaBlock { kind: 'para'; text: string; images: number; para: Element; parts: InlinePart[]; chunkIndex: number; chunkCount: number }
export interface OwpTableBlock { kind: 'table'; rows: OwpCell[][]; caption: OwpBlock[] | null; tbl: Element; para: Element }
export type OwpBlock = OwpParaBlock | OwpTableBlock;
interface OwpCell { colSpan: number; rowSpan: number; blocks: OwpBlock[]; tc?: Element }
/** One text-bearing node inside a paragraph: an <hp:t>, an <hp:lineBreak/>, an <hp:tab/> or an <hp:pic>. */
interface InlinePart { run: Element; node: Element; text: string; picture: boolean }

const ln = (el: Element) => localName(el);

// ── Reading the OWPML ─────────────────────────────────────────────────────────────────────────────────────────

/**
 * The blocks a container renders as, in the order html-renderer.ts emits them: a paragraph's text chunks and the
 * tables lifted out of it, then its own tables. A container is a section root, a cell's <hp:subList>, or a
 * caption's.
 */
export function owpmlBlocks(container: Element): OwpBlock[] {
  const out: OwpBlock[] = [];
  for (const child of Array.from(container.children)) {
    if (ln(child) === 'p') out.push(...owpmlParagraph(child));
    else if (ln(child) === 'tbl') out.push(owpmlTable(child, child));
  }
  return out;
}

/**
 * One <hp:p> as the renderer splits it: inline text chunks with the tables found between them. A paragraph that
 * renders nothing still emits one empty block, as the renderer emits one empty <p> for it.
 */
export function owpmlParagraph(para: Element): OwpBlock[] {
  const chunks: Array<{ kind: 'inline'; parts: InlinePart[] } | { kind: 'table'; el: Element }> = [];
  let buffer: InlinePart[] = [];
  const flush = () => {
    if (buffer.length) chunks.push({ kind: 'inline', parts: buffer });
    buffer = [];
  };
  for (const child of Array.from(para.children)) {
    if (ln(child) === 'run') {
      for (const node of Array.from(child.children)) {
        const name = ln(node);
        if (name === 't') {
          const text = mapPuaStringToUnicode(hwpxTextOf(node));
          if (text) buffer.push({ run: child, node, text, picture: false });
        } else if (name === 'lineBreak') buffer.push({ run: child, node, text: '\n', picture: false });
        else if (name === 'tab') buffer.push({ run: child, node, text: '\t', picture: false });
        else if (name === 'pic') buffer.push({ run: child, node, text: '', picture: true });
        else if (name === 'tbl') {
          flush();
          chunks.push({ kind: 'table', el: node });
        } else if (name === 'rect') {
          for (const tbl of findDirectTables(node)) {
            flush();
            chunks.push({ kind: 'table', el: tbl });
          }
        }
      }
    } else if (ln(child) === 'lineBreak') buffer.push({ run: child, node: child, text: '\n', picture: false });
  }
  flush();
  // The renderer leaves out a table with no rows, so a chunk for it would have no block on the HTML side.
  const kept = chunks.filter((c) => c.kind === 'inline' || children(c.el, 'tr').length > 0);
  if (!kept.length) return [{ kind: 'para', text: '', images: 0, para, parts: [], chunkIndex: 0, chunkCount: 1 }];
  return kept.map((chunk, i) =>
    chunk.kind === 'inline'
      ? {
          kind: 'para' as const,
          text: chunk.parts.map((p) => p.text).join(''),
          images: chunk.parts.filter((p) => p.picture).length,
          para,
          parts: chunk.parts,
          chunkIndex: i,
          chunkCount: kept.length
        }
      : owpmlTable(chunk.el, para)
  );
}

function owpmlTable(tbl: Element, para: Element): OwpTableBlock {
  const rows = children(tbl, 'tr').map((row) =>
    findDirectCells(row).map((cell) => {
      const span = findChild(cell, 'cellSpan');
      const sub = find(cell, 'subList');
      return {
        colSpan: Number(span?.getAttribute('colSpan') ?? 1) || 1,
        rowSpan: Number(span?.getAttribute('rowSpan') ?? 1) || 1,
        blocks: owpmlBlocks(sub ?? cell),
        tc: cell
      };
    })
  );
  const capEl = findChild(tbl, 'caption');
  const caption = capEl ? owpmlBlocks(findChild(capEl, 'subList') ?? capEl) : null;
  // The renderer leaves out a caption that renders to nothing.
  return { kind: 'table', tbl, para, rows, caption: caption?.some(nonEmpty) ? caption : null };
}

const nonEmpty = (b: { kind: string; text?: string; images?: number }): boolean => (b.kind === 'para' ? !!b.text?.trim() || (b.images ?? 0) > 0 : true);

// ── Reading the edited HTML ───────────────────────────────────────────────────────────────────────────────────

const BLOCK_TAGS = new Set(BLOCK_LIST);
const TRANSPARENT = new Set(TRANSPARENT_TAGS);
const SKIPPED = new Set(SKIPPED_TAGS);

/**
 * The blocks of a container, in order. `breaks` carries a forced page break (break-before or break-after: page,
 * on the block itself, a wrapper it opens, or an empty element such as the renderer's own hwp-pagebreak marker)
 * on to the next block, which is where OWPML keeps one: on the paragraph it comes before.
 */
export function htmlBlocks(container: Element, breaks: { pending: boolean } = { pending: false }): Block[] {
  const out: Block[] = [];
  const push = (block: Block) => {
    if (breaks.pending) block.breakBefore = true;
    breaks.pending = false;
    out.push(block);
  };
  // Text and inline elements standing in the container itself (a cell written as <td>합계 <b>3,000</b>원</td>) are
  // one paragraph, as a browser shows them, not dropped or split element by element: wrapped in a <p> of their own.
  const isInline = (node: Node) =>
    node.nodeType === 3 ||
    (node.nodeType === 1 && !['table'].includes((node as Element).tagName.toLowerCase()) && !BLOCK_TAGS.has((node as Element).tagName.toLowerCase()) && !TRANSPARENT.has((node as Element).tagName.toLowerCase()) && !SKIPPED.has((node as Element).tagName.toLowerCase()));
  const hasLooseText = Array.from(container.childNodes).some((n) => n.nodeType === 3 && (n.nodeValue ?? '').trim());
  if (hasLooseText && container.ownerDocument) {
    const doc = container.ownerDocument;
    let run: Node[] = [];
    const wrap = () => {
      const meaningful = run.some((n) => (n.nodeType === 3 ? (n.nodeValue ?? '').trim() : true));
      if (meaningful) {
        const p = doc.createElement('p');
        container.insertBefore(p, run[0]);
        for (const n of run) p.appendChild(n);
      }
      run = [];
    };
    for (const node of Array.from(container.childNodes)) {
      if (isInline(node)) run.push(node);
      else if (run.length) wrap();
    }
    if (run.length) wrap();
  }
  for (const child of Array.from(container.children)) {
    const tag = child.tagName.toLowerCase();
    if (SKIPPED.has(tag)) continue;
    if (forcesBreak(child, 'before')) breaks.pending = true;
    if (tag === 'table') push(htmlTable(child));
    else if (BLOCK_TAGS.has(tag)) push(htmlPara(child));
    else if (TRANSPARENT.has(tag)) {
      // A wrapper holding blocks is walked through; one holding only text is a paragraph of its own, so what
      // was written outside a <p> is still seen rather than lost.
      const inner = htmlBlocks(child, breaks);
      if (inner.length) out.push(...inner);
      else if (htmlText(child).trim() || child.getElementsByTagName('img').length) push(htmlPara(child));
    } else push(htmlPara(child));
    if (forcesBreak(child, 'after')) breaks.pending = true;
  }
  return out;
}

/** Whether an element's own style forces a page break on that side of it. */
function forcesBreak(el: Element, side: 'before' | 'after'): boolean {
  const style = el.getAttribute('style') ?? '';
  const value = new RegExp(`(?:^|;)\\s*(?:page-)?break-${side}\\s*:\\s*([a-z-]+)`, 'i').exec(style)?.[1]?.toLowerCase();
  return value === 'page' || value === 'always' || value === 'left' || value === 'right' || value === 'recto' || value === 'verso';
}

function htmlTable(table: Element): TableBlock {
  const rows: Cell[][] = [];
  const collectRows = (parent: Element) => {
    for (const child of Array.from(parent.children)) {
      const tag = child.tagName.toLowerCase();
      if (tag === 'tr')
        rows.push(
          Array.from(child.children)
            .filter((c) => ['td', 'th'].includes(c.tagName.toLowerCase()))
            .map((cell) => ({
              colSpan: Number(cell.getAttribute('colspan') ?? 1) || 1,
              rowSpan: Number(cell.getAttribute('rowspan') ?? 1) || 1,
              blocks: htmlBlocks(cell),
              el: cell
            }))
        );
      else if (['thead', 'tbody', 'tfoot'].includes(tag)) collectRows(child);
    }
  };
  collectRows(table);
  const capEl = Array.from(table.children).find((c) => c.tagName.toLowerCase() === 'caption');
  const caption = capEl ? htmlBlocks(capEl) : null;
  return { kind: 'table', rows, caption: caption?.length ? caption : capEl && htmlText(capEl).trim() ? [htmlPara(capEl)] : null };
}

function htmlPara(el: Element): ParaBlock {
  // An <img> standing on its own between blocks is a paragraph holding that picture.
  const images = el.tagName.toLowerCase() === 'img' ? [el] : Array.from(el.getElementsByTagName('img'));
  return { kind: 'para', text: htmlText(el), images: images.length, pictures: images.map(htmlPicture), el };
}

/** A length in HWPUNIT from a CSS length, for the units that convert exactly; 0 for any other. */
export function cssLengthToHwpUnit(value: string): number {
  const match = /^\s*(-?[\d.]+)\s*(mm|cm|pt|pc|in|px)\s*$/.exec(value);
  if (!match) return 0;
  const n = Number(match[1]);
  if (!Number.isFinite(n)) return 0;
  // A HWPUNIT is 1/7200 inch; a CSS pixel is 1/96 inch, and the rest are exact fractions of one too.
  const perUnit: Record<string, number> = { in: 7200, pt: 100, pc: 1200, mm: 7200 / 25.4, cm: 7200 / 2.54, px: 75 };
  return Math.round(n * perUnit[match[2]]);
}

function htmlPicture(img: Element): HtmlPicture {
  const style = img.getAttribute('style') ?? '';
  const declared = (name: string) => new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`).exec(style)?.[1] ?? '';
  return {
    src: img.getAttribute('src') ?? '',
    width: cssLengthToHwpUnit(declared('width') || `${img.getAttribute('width') ?? ''}px`),
    height: cssLengthToHwpUnit(declared('height') || `${img.getAttribute('height') ?? ''}px`),
    el: img
  };
}

/**
 * The text a block reads as, the way the renderer wrote it: <br> is a line break, the bullet the renderer
 * prefixed from the paragraph shape is not text, and neither is the zero-width space it uses to keep an empty
 * paragraph's height. The same counting as MEASURE_SCRIPT, so measured offsets mean the same thing here.
 */
function htmlText(el: Element): string {
  let out = '';
  const visit = (node: Node) => {
    if (node.nodeType === 3) {
      out += node.nodeValue ?? '';
      return;
    }
    if (node.nodeType !== 1) return;
    const element = node as Element;
    const tag = element.tagName.toLowerCase();
    if (tag === 'br') {
      out += '\n';
      return;
    }
    if (SKIPPED.has(tag)) return;
    if ((element.getAttribute('class') ?? '').split(/\s+/).includes('hwp-bullet')) return;
    for (let c = element.firstChild; c; c = c.nextSibling) visit(c);
  };
  for (let c = el.firstChild; c; c = c.nextSibling) visit(c);
  // A variation selector (U+FE00-FE0F, U+E0100-E01EF: ✓ written as ✓︎) only picks a glyph's look in a browser and
  // 한글 shows it as a box of its own, so it is no text either; MEASURE_SCRIPT skips it the same way.
  return out.replace(/[\u200b\ufe00-\ufe0f]|\udb40[\udd00-\uddef]/g, '').replace(/\u00a0/g, ' ');
}

/**
 * Give each paragraph read from the HTML the style the browser computed for it, and each picture the size the
 * browser drew it at.
 *
 * MEASURE_SCRIPT walks the laid-out page the way htmlBlocks walks the HTML, so the n-th measured block is the
 * n-th paragraph here. The text has to agree as well: a paragraph two parsers read differently takes nothing,
 * and keeps the formatting of the original it is written into.
 */
export function attachMeasurement(blocks: Block[], root: Element, measurement: HwpxMeasurement | undefined): void {
  if (!measurement) return;
  const paras = flatParagraphs(blocks);
  const measured = measurement.blocks;
  let at = 0;
  for (const para of paras) {
    if (para.kind !== 'para') continue;
    const found = measured.findIndex((m, i) => i >= at && i < at + 4 && m.text === para.text);
    if (found < 0) continue;
    at = found + 1;
    para.style = measured[found].style;
    para.measured = measured[found];
  }
  // The tables of the flow itself, in order: the ones the top-level list holds.
  const flowTables = blocks.filter((b): b is TableBlock => b.kind === 'table');
  if (measurement.tables && measurement.tables.length === flowTables.length) flowTables.forEach((t, i) => (t.box = measurement.tables![i]));
  const images = Array.from(root.getElementsByTagName('img'));
  const sizes = measurement.images;
  if (!sizes || sizes.length !== images.length) return;
  const index = new Map<Element, number>(images.map((img, i) => [img as Element, i]));
  for (const para of paras)
    for (const picture of para.pictures ?? []) {
      const i = picture.el ? index.get(picture.el) : undefined;
      const size = i === undefined ? undefined : sizes[i];
      if (size && size.width > 0 && size.height > 0) picture.drawn = { width: Math.round(size.width * 75), height: Math.round(size.height * 75) };
    }
}

/** The element a document's blocks are read from: its <article>, else its <body>, else the document itself. */
export function htmlRoot(html: string): Element {
  const Parser = (globalThis as unknown as { DOMParser: typeof DOMParser }).DOMParser;
  const wrapped = html.includes('<body') || html.includes('<article') ? html : `<body>${html}</body>`;
  const doc = new Parser().parseFromString(wrapped, 'text/html');
  const article = doc.getElementsByTagName('article')[0];
  if (article) return article;
  const body = doc.getElementsByTagName('body')[0];
  return body ?? doc.documentElement;
}

// ── Aligning the two block lists ──────────────────────────────────────────────────────────────────────────────

/** What a block is matched by: a table by its grid, a paragraph by its text with incidental spacing ignored. */
function key(block: Block): string {
  if (block.kind === 'table') return `T:${block.rows.length}x${Math.max(0, ...block.rows.map((r) => r.reduce((n, c) => n + c.colSpan, 0)))}`;
  return `P:${block.text.replace(/\s+/g, ' ').trim()}`;
}

type Step =
  | { op: 'same'; a: number; b: number }
  | { op: 'change'; a: number; b: number }
  | { op: 'add'; b: number; after: number }
  | { op: 'remove'; a: number };

/**
 * Line up the OWPML blocks `a` with the edited blocks `b`. Unchanged blocks anchor the alignment (a longest
 * common subsequence of their keys); in a stretch that differs, blocks are paired in order, so an edited
 * paragraph keeps its own OWPML paragraph and its formatting and only the remainder is an addition or a
 * deletion. A table is never paired with a paragraph.
 */
function align(a: Block[], b: Block[]): Step[] {
  const ka = a.map(key);
  const kb = b.map(key);
  const lcs: number[][] = Array.from({ length: ka.length + 1 }, () => new Array<number>(kb.length + 1).fill(0));
  for (let i = ka.length - 1; i >= 0; i--)
    for (let j = kb.length - 1; j >= 0; j--) lcs[i][j] = ka[i] === kb[j] ? lcs[i + 1][j + 1] + 1 : Math.max(lcs[i + 1][j], lcs[i][j + 1]);
  const steps: Step[] = [];
  let i = 0;
  let j = 0;
  let lastA = -1;
  const settle = (removed: number[], added: number[]) => {
    const pairs: Array<[number, number]> = [];
    const spare: number[] = [];
    const pool = [...removed];
    for (const bi of added) {
      const at = pool.findIndex((ai) => (a[ai].kind === 'table') === (b[bi].kind === 'table'));
      if (at < 0) spare.push(bi);
      else pairs.push([pool.splice(at, 1)[0], bi]);
    }
    for (const [ai, bi] of pairs.sort((x, y) => x[0] - y[0])) {
      steps.push({ op: 'change', a: ai, b: bi });
      lastA = ai;
    }
    for (const ai of pool) steps.push({ op: 'remove', a: ai });
    for (const bi of spare) steps.push({ op: 'add', b: bi, after: lastA });
  };
  while (i < ka.length || j < kb.length) {
    if (i < ka.length && j < kb.length && ka[i] === kb[j]) {
      steps.push({ op: 'same', a: i, b: j });
      lastA = i;
      i++;
      j++;
      continue;
    }
    const removed: number[] = [];
    const added: number[] = [];
    while (i < ka.length || j < kb.length) {
      if (i < ka.length && j < kb.length && ka[i] === kb[j]) break;
      if (j >= kb.length || (i < ka.length && lcs[i + 1][j] >= lcs[i][j + 1])) removed.push(i++);
      else added.push(j++);
    }
    settle(removed, added);
  }
  return steps;
}

// ── Writing a change back into the OWPML ──────────────────────────────────────────────────────────────────────

function element(doc: Document, name: string): Element {
  return doc.createElementNS(HP_NS, `hp:${name}`);
}

/**
 * The nodes `text` becomes inside a run: one <hp:t>, with a line break or a tab written inside it where the text has
 * one. That is where 한글 writes them and where it reads them: a <hp:lineBreak/> beside the <hp:t> instead, directly
 * in the run, is ignored, and the lines it should have broken run on.
 */
function textNodes(doc: Document, text: string): Node[] {
  if (!text) return [];
  const t = element(doc, 't');
  for (const piece of text.split(/(\n|\t)/)) {
    if (!piece) continue;
    if (piece === '\n') t.appendChild(element(doc, 'lineBreak'));
    else if (piece === '\t') t.appendChild(element(doc, 'tab'));
    else t.appendChild(doc.createTextNode(piece));
  }
  return [t];
}

/**
 * Put `text` in place of a block's text, keeping as much of its formatting as the change allows: what the edit
 * left untouched at either end stays in the runs that held it, and the part that changed is written into the run
 * that held the start of it. So a value typed after a bold label keeps the label bold, and a cell rewritten
 * whole takes its first run's style.
 */
export function writeText(block: OwpParaBlock, text: string): void {
  const doc = block.para.ownerDocument;
  if (!doc) return;
  const parts = block.parts;
  const old = parts.map((p) => p.text).join('');
  if (old === text) return;
  let head = 0;
  while (head < old.length && head < text.length && old[head] === text[head]) head++;
  let tail = 0;
  while (tail < old.length - head && tail < text.length - head && old[old.length - 1 - tail] === text[text.length - 1 - tail]) tail++;
  const from = head;
  const to = old.length - tail;
  const middle = text.slice(head, text.length - tail);
  // Nothing to anchor to (an empty paragraph, or one of pictures only): the text goes in the first run.
  const anchorRun = parts.find((p) => !p.picture)?.run ?? parts[0]?.run ?? children(block.para, 'run')[0];
  if (!anchorRun) {
    const run = element(doc, 'run');
    for (const node of textNodes(doc, text)) run.appendChild(node);
    block.para.insertBefore(run, children(block.para, 'linesegarray')[0] ?? null);
    return;
  }
  let written = !middle;
  let at = 0;
  for (const part of parts) {
    const start = at;
    const end = at + part.text.length;
    at = end;
    if (part.picture) continue;
    const keptStart = part.text.slice(0, Math.max(0, Math.min(part.text.length, from - start)));
    const keptEnd = part.text.slice(Math.max(0, Math.min(part.text.length, to - start)));
    const insert = !written && end >= from ? middle : '';
    if (insert) written = true;
    const value = keptStart + insert + keptEnd;
    if (value === part.text) continue;
    const run = part.run;
    for (const node of textNodes(doc, value)) run.insertBefore(node, part.node);
    run.removeChild(part.node);
  }
  if (!written) for (const node of textNodes(doc, middle)) anchorRun.appendChild(node);
}

/** Drop everything a paragraph says, keeping its runs and their character shapes so a clone can be rewritten. */
function emptyRuns(para: Element): void {
  for (const run of children(para, 'run'))
    for (const node of Array.from(run.children)) if (['t', 'lineBreak', 'tab', 'pic', 'tbl', 'rect'].includes(ln(node))) run.removeChild(node);
  for (const node of Array.from(para.children)) if (ln(node) === 'lineBreak') para.removeChild(node);
}

/** Remove the nodes one block of a paragraph was read from; the paragraph goes too once it says nothing. */
function removeBlock(block: OwpBlock): void {
  if (block.kind === 'table') block.tbl.parentNode?.removeChild(block.tbl);
  else for (const part of block.parts) part.run.removeChild(part.node);
  const para = block.para;
  if (owpmlParagraph(para).some(nonEmpty)) return;
  // Keep a paragraph that is all its container has: a cell with no paragraph at all is not a cell any more.
  const container = para.parentNode as Element | null;
  if (container && children(container, 'p').length <= 1) {
    emptyRuns(para);
    return;
  }
  container?.removeChild(para);
}

/** A new paragraph beside `model`, with its paragraph and character shapes but none of its text. */
function cloneParagraph(model: Element, text: string): Element {
  const copy = model.cloneNode(true) as Element;
  emptyRuns(copy);
  model.parentNode!.insertBefore(copy, model.nextSibling);
  const first = owpmlParagraph(copy).find((b): b is OwpParaBlock => b.kind === 'para');
  if (first) writeText(first, text);
  return copy;
}

// ── Carrying the edit across ──────────────────────────────────────────────────────────────────────────────────

export interface Carry {
  gaps: HwpxGap[];
  applied: HwpxApplied;
  /** Pictures the edit added, to be written into the document once the text is in (hwpx/pictures.ts). */
  pictures: Array<{ para: Element; where: string; picture: HtmlPicture }>;
  /** Every paragraph of the document with the edited paragraph it now holds, for its formatting (hwpx/format-apply.ts). */
  paragraphs: Array<{ para: Element; chunk: number; chunks: number; block: ParaBlock }>;
  /** The document's tables as they were read, for a table the edit added to be made from one of the same grid. */
  models?: OwpTableBlock[];
  /** The next free drawing-object id (hp:tbl, hp:pic ... `id`), for an object copied into the document. */
  objectIds?: { next: number };
  /** Every table of the sections' own flow with the edited table it now holds, for how it may break across pages. */
  flowTables?: Array<{ tbl: Element; para: Element; block: TableBlock }>;
  /**
   * The HTML was rendered before line breaks inside an <hp:t> were read (no RENDERED_BREAKS mark): a paragraph that
   * reads as its original less those breaks is the original, not an edit that removed them.
   */
  legacyBreaks?: boolean;
  /** Each border/fill shape's background colour (header borderFills: #RRGGBB, null for none), for building a table. */
  cellFills?: Map<string, string | null>;
}

/** Each border/fill shape's solid background colour (#RRGGBB, upper case), or null where it has none. */
export function cellFillsOf(header: Document): Map<string, string | null> {
  const out = new Map<string, string | null>();
  for (const bf of Array.from(header.getElementsByTagNameNS('*', 'borderFill'))) {
    const brush = bf.getElementsByTagNameNS('*', 'winBrush')[0];
    const face = brush?.getAttribute('faceColor') ?? '';
    out.set(bf.getAttribute('id') ?? '', /^#[0-9a-f]{6}$/i.test(face) && !/^none$/i.test(face) ? face.toUpperCase() : null);
  }
  return out;
}

/** A cell's solid background as the edit states it (#RRGGBB), or null: none, or one that is no plain colour. */
function cellBackground(td: Element | undefined): string | null {
  if (!td) return null;
  const value = (declared(td, 'background-color') || declared(td, 'background')).trim();
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(value)?.[1];
  if (hex) return `#${(hex.length === 3 ? [...hex].map((c) => c + c).join('') : hex).toUpperCase()}`;
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/i.exec(value);
  if (rgb && (rgb[4] === undefined || Number(rgb[4]) > 0))
    return `#${rgb.slice(1, 4).map((v) => Math.min(255, Number(v)).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
  return null;
}

/** Marks HTML rendered with the line breaks 한글 writes inside an <hp:t>; HTML without it was rendered without them. */
export const RENDERED_BREAKS = '<meta name="hwp-line-breaks" content="in-text">';

/**
 * Put back the line breaks an older rendering left out of `b`: 한글's own, written inside an <hp:t>, which the renderer
 * once read as no text. Only when that is the whole difference; the edited block's character offsets move with them.
 */
function restoreInnerBreaks(a: OwpParaBlock, b: ParaBlock): boolean {
  const removed: number[] = [];
  let at = 0;
  for (const part of a.parts) {
    if (!part.picture && ln(part.node) === 't')
      for (let i = 0; i < part.text.length; i++) if (part.text[i] === '\n') removed.push(at + i);
    at += part.text.length;
  }
  if (!removed.length) return false;
  const without = [...a.text].filter((_, i) => !removed.includes(i)).join('');
  if (without !== b.text) return false;
  // An offset into the text without the breaks, as an offset into the text with them.
  const shift = (offset: number) => {
    let out = offset;
    for (const r of removed) if (r <= out) out++;
    return out;
  };
  b.text = a.text;
  if (b.style) b.style = { ...b.style, runs: b.style.runs.map((r) => ({ ...r, start: shift(r.start), end: shift(r.end) })) };
  return true;
}

/**
 * Walk the two block lists together and write the differences into the OWPML. Matched tables are walked into
 * cell by cell; everything with no counterpart is applied where it can be and reported where it cannot.
 */
export function carry(owp: OwpBlock[], edited: Block[], where: string, out: Carry, level: 'section' | 'nested' = 'nested'): void {
  const steps = align(owp, edited);
  // A page break belongs to a paragraph of the section itself, never its first one: a section starts a page anyway.
  const breakAt = (para: Element, chunk: number, block: Block) => {
    if (level !== 'section' || chunk !== 0) return;
    const section = para.parentNode as Element | null;
    if (!section || children(section, 'p')[0] === para) return;
    const wanted = block.breakBefore ? '1' : '0';
    const current = para.getAttribute('pageBreak') === '1' || para.getAttribute('pageBreak')?.toUpperCase() === 'TRUE' ? '1' : '0';
    if (wanted === current) return;
    para.setAttribute('pageBreak', wanted);
    out.applied.pageBreaks++;
  };
  // Additions come after the changes, so a split paragraph's clone goes after the paragraph it came from.
  const later: Array<{ model: Element; blocks: Block[] }> = [];
  const pushAdd = (model: Element, block: Block) => {
    const last = later.at(-1);
    if (last && last.model === model) last.blocks.push(block);
    else later.push({ model, blocks: [block] });
  };
  for (const step of steps) {
    if (step.op === 'remove') {
      const a = owp[step.a];
      removeBlock(a);
      if (a.kind === 'table') out.applied.tablesRemoved++;
      else out.applied.removed++;
      continue;
    }
    if (step.op === 'add') {
      const b = edited[step.b];
      const model = step.after >= 0 ? owp[step.after] : (owp.find((x) => x.kind === 'para') ?? owp[0]);
      if (!model) {
        out.gaps.push(
          b.kind === 'table'
            ? { kind: 'table', where, detail: `a table of ${b.rows.length} row(s) added here is not in the .hwpx` }
            : { kind: 'paragraph', where, detail: `no paragraph to take the shape of: "${snippet(b.text)}" is not in the .hwpx` }
        );
        continue;
      }
      pushAdd(model.para, b);
      continue;
    }
    const a = owp[step.a];
    const b = edited[step.b];
    if (a.kind === 'table' && b.kind === 'table') {
      // Only a table its paragraph starts with can have the paragraph's break before it.
      const lead = owpmlParagraph(a.para)[0];
      if (lead?.kind === 'table' && lead.tbl === a.tbl) breakAt(a.para, 0, b);
      if (level === 'section') out.flowTables?.push({ tbl: a.tbl, para: a.para, block: b });
      carryTable(a, b, where, out);
      continue;
    }
    if (a.kind !== 'para' || b.kind !== 'para') continue; // align never pairs these; kept for safety.
    // Pictures the edit put in this paragraph that the original did not have. The original's own are left
    // alone, so only the surplus is added, newest last.
    for (const picture of (b.pictures ?? []).slice(a.images)) takePicture(a.para, picture, where, out);
    out.paragraphs.push({ para: a.para, chunk: a.chunkIndex, chunks: a.chunkCount, block: b });
    breakAt(a.para, a.chunkIndex, b);
    if (a.text === b.text) continue;
    if (out.legacyBreaks && restoreInnerBreaks(a, b)) continue;
    // Text beside a table in one paragraph is written among its own runs; with none of those there is no place
    // in the paragraph that is this text's rather than the table's.
    if (a.chunkCount > 1 && !a.parts.some((p) => !p.picture)) {
      out.gaps.push({ kind: 'paragraph', where, detail: `changed text around a table inside one paragraph: "${snippet(b.text)}"` });
      continue;
    }
    writeText(a, b.text);
    out.applied.changed++;
  }
  for (const { model, blocks } of later) {
    let at = model;
    for (const block of blocks) {
      if (block.kind === 'table') {
        // A copy of one of the original's tables of the same grid; else one built cell by cell in the look of the
        // original's nearest table (buildTable).
        const made = cloneTable(at, block, out) ?? buildTable(at, block, out);
        if (!made) {
          out.gaps.push({ kind: 'table', where, detail: `a table of ${block.rows.length} row(s) added here has no table in the original to take its look from, so it is not in the .hwpx` });
          continue;
        }
        at = made.para;
        out.applied.tablesAdded++;
        breakAt(at, 0, block);
        if (level === 'section') out.flowTables?.push({ tbl: made.tbl, para: made.para, block });
        carryTable(made, block, where, out);
        continue;
      }
      at = cloneParagraph(at, block.text);
      out.applied.added++;
      out.paragraphs.push({ para: at, chunk: 0, chunks: 1, block });
      breakAt(at, 0, block);
      for (const picture of block.pictures ?? []) takePicture(at, picture, where, out);
    }
  }
}

/**
 * Take a picture the edit added, to be written in later, or say why it cannot be.
 *
 * A document is never built by fetching anything, so a picture has to carry its own bytes; and a size has to be
 * stated, because OWPML draws a picture at the size the document gives it and there is nothing to guess from.
 */
function takePicture(para: Element, picture: HtmlPicture, where: string, out: Carry): void {
  if (!/^data:/i.test(picture.src)) {
    out.gaps.push({ kind: 'image', where, detail: `an image is linked rather than embedded (${picture.src.slice(0, 60)}), so it is not in the .hwpx` });
    return;
  }
  // The size the browser drew it at is what the owner saw, so it stands over the declared one when there is one.
  const size = picture.drawn ?? picture;
  if (size.width <= 0 || size.height <= 0) {
    out.gaps.push({ kind: 'image', where, detail: 'an image states no size in a unit that converts exactly (mm, pt or px), so it is not in the .hwpx' });
    return;
  }
  out.pictures.push({ para, where, picture: { ...picture, width: size.width, height: size.height } });
}

/** A row's shape: each cell's spans. Two rows of one shape can stand in for each other. */
const rowShape = (row: Array<{ colSpan: number; rowSpan: number }>) => row.map((c) => `${c.colSpan}x${c.rowSpan}`).join(',');
const blocksKey = (blocks: Array<Block | OwpBlock>): string =>
  blocks.map((b) => (b.kind === 'para' ? b.text.replace(/\s+/g, ' ').trim() : `T${b.rows.length}`)).join('\u0002');
const rowKey = (row: Array<{ blocks: Array<Block | OwpBlock> }>) => row.map((c) => blocksKey(c.blocks)).join('\u0001');

/**
 * Line up a table's rows with the edited table's. Rows whose cells say the same anchor it; in a stretch that
 * differs, rows of the same shape are paired in order, so an edited row keeps its own row. What is left over
 * was removed (`a` with no `b`) or added (`b` with no `a`).
 */
function alignRows(a: Array<Array<{ colSpan: number; rowSpan: number; blocks: OwpBlock[] }>>, b: Array<Array<{ colSpan: number; rowSpan: number; blocks: Block[] }>>): Array<{ a?: number; b?: number }> {
  if (a.length === b.length) return a.map((_, i) => ({ a: i, b: i }));
  const ka = a.map(rowKey);
  const kb = b.map(rowKey);
  const lcs: number[][] = Array.from({ length: ka.length + 1 }, () => new Array<number>(kb.length + 1).fill(0));
  for (let i = ka.length - 1; i >= 0; i--)
    for (let j = kb.length - 1; j >= 0; j--) lcs[i][j] = ka[i] === kb[j] ? lcs[i + 1][j + 1] + 1 : Math.max(lcs[i + 1][j], lcs[i][j + 1]);
  const out: Array<{ a?: number; b?: number }> = [];
  let i = 0;
  let j = 0;
  const settle = (removed: number[], added: number[]) => {
    const pool = [...removed];
    const paired: Array<{ a?: number; b?: number }> = [];
    for (const bj of added) {
      const at = pool.findIndex((ai) => rowShape(a[ai]) === rowShape(b[bj]));
      if (at < 0) paired.push({ b: bj });
      else paired.push({ a: pool.splice(at, 1)[0], b: bj });
    }
    for (const ai of pool) paired.push({ a: ai });
    // Removals first, then the rest in the edited order, so an added row follows the row it was written after.
    out.push(...paired.filter((p) => p.b === undefined), ...paired.filter((p) => p.b !== undefined).sort((x, y) => x.b! - y.b!));
  };
  while (i < ka.length || j < kb.length) {
    if (i < ka.length && j < kb.length && ka[i] === kb[j]) {
      out.push({ a: i++, b: j++ });
      continue;
    }
    const removed: number[] = [];
    const added: number[] = [];
    while (i < ka.length || j < kb.length) {
      if (i < ka.length && j < kb.length && ka[i] === kb[j]) break;
      if (j >= kb.length || (i < ka.length && lcs[i + 1][j] >= lcs[i][j + 1])) removed.push(i++);
      else added.push(j++);
    }
    settle(removed, added);
  }
  return out;
}

/** The rows a cell starting in row `r` spans down to, for every row: [first, last] row index of each cell. */
function rowSpans(trs: Element[]): Array<Array<[number, number]>> {
  return trs.map((tr, r) =>
    findDirectCells(tr).map((cell) => {
      const span = findChild(cell, 'cellSpan');
      const rows = Math.max(1, Number(span?.getAttribute('rowSpan') ?? 1) || 1);
      return [r, r + rows - 1] as [number, number];
    })
  );
}

/** Whether row `r` can go without breaking a merged cell: none of its cells spans down, and none from above spans into it. */
function rowRemovable(spans: Array<Array<[number, number]>>, r: number): boolean {
  if (spans[r].some(([, last]) => last > r)) return false;
  return !spans.slice(0, r).some((row) => row.some(([, last]) => last >= r));
}

/** Whether a row can go in after row `r` (-1 for before the first) without cutting through a merged cell. */
function rowInsertable(spans: Array<Array<[number, number]>>, r: number): boolean {
  return !spans.slice(0, r + 1).some((row) => row.some(([, last]) => last > r));
}

function cellHeight(tr: Element): number {
  return Math.max(0, ...findDirectCells(tr).map((cell) => Number(findChild(cell, 'cellSz')?.getAttribute('height') ?? 0) || 0));
}

/** An empty cell: its first paragraph kept, emptied, and every other one gone. */
function emptyCell(cell: Element): void {
  const sub = find(cell, 'subList') ?? cell;
  const paras = children(sub, 'p');
  for (const para of paras.slice(1)) sub.removeChild(para);
  for (const tbl of children(sub, 'tbl')) sub.removeChild(tbl);
  if (paras[0]) emptyRuns(paras[0]);
}

/**
 * Carry an edited table into the original's: cell by cell along rows lined up by `alignRows`, with the rows the
 * edit added made from a row of the same shape and the rows it removed taken out. A row is only added or removed
 * where no merged cell crosses it; the table's row count and every cell's row address are rewritten to match,
 * because a reader refuses a table whose rowCnt is not its number of rows.
 */
function carryTable(owp: OwpTableBlock, edited: TableBlock, where: string, out: Carry): void {
  const trs = children(owp.tbl, 'tr');
  let plan = alignRows(owp.rows, edited.rows);
  // With no row in common the edit is a different grid, not this one with rows added or taken away: its rows
  // are written into the original's in order and the difference is reported, rather than every row replaced.
  if (!plan.some((p) => p.a !== undefined && p.b !== undefined)) {
    out.gaps.push({
      kind: 'structure',
      where,
      detail: `table rows differ (${owp.rows.length} in the original, ${edited.rows.length} now) and no row is the same; the extra rows are not in the .hwpx`
    });
    plan = Array.from({ length: Math.min(owp.rows.length, edited.rows.length) }, (_, i) => ({ a: i, b: i }));
  }
  const structural = plan.some((p) => p.a === undefined || p.b === undefined);
  const zoned = children(owp.tbl, 'cellzoneList').length > 0;
  const spans = rowSpans(trs);
  const carryRow = (cells: OwpCell[], row: Cell[], label: number) => {
    const n = Math.min(cells.length, row.length);
    if (cells.length !== row.length)
      out.gaps.push({ kind: 'structure', where, detail: `row ${label} has ${cells.length} cell(s) in the original and ${row.length} now` });
    for (let c = 0; c < n; c++) {
      carry(cells[c].blocks, row[c].blocks, `${where} > table row ${label} cell ${c + 1}`, out);
      if (cells[c].tc && row[c].el && carryCellBox(cells[c].tc!, row[c].el!)) out.applied.cellsResized++;
    }
  };
  let lastA = -1;
  let heightDelta = 0;
  const removed: Element[] = [];
  const inserts: Array<{ after: number; row: Cell[]; label: number }> = [];
  for (const step of plan) {
    if (step.a !== undefined && step.b !== undefined) {
      carryRow(owp.rows[step.a], edited.rows[step.b], step.b + 1);
      lastA = step.a;
    } else if (step.a !== undefined) {
      if (zoned || !rowRemovable(spans, step.a)) {
        out.gaps.push({ kind: 'structure', where, detail: `row ${step.a + 1} of the original was removed in the edit, but a merged cell crosses it, so it is still in the .hwpx` });
        continue;
      }
      removed.push(trs[step.a]);
    } else if (step.b !== undefined) inserts.push({ after: lastA, row: edited.rows[step.b], label: step.b + 1 });
  }
  // Added rows, each a copy of a row of its shape: the one it follows when that has the shape, else the nearest.
  const placed = new Map<number, Element>();
  for (const { after, row, label } of inserts) {
    const shape = rowShape(row);
    const candidates = owp.rows.map((r, i) => i).filter((i) => rowShape(owp.rows[i]) === shape && spans[i].every(([first, last]) => first === last));
    const model = candidates.sort((x, y) => Math.abs(x - after) - Math.abs(y - after) || y - x)[0];
    if (zoned || model === undefined || !rowInsertable(spans, after)) {
      out.gaps.push({ kind: 'structure', where, detail: `a row added at row ${label} has no row of the same cells to be made from, or would cut through a merged cell, so it is not in the .hwpx` });
      continue;
    }
    const copy = trs[model].cloneNode(true) as Element;
    for (const cell of findDirectCells(copy)) emptyCell(cell);
    const anchor = placed.get(after) ?? (after >= 0 ? trs[after] : null);
    if (anchor) owp.tbl.insertBefore(copy, anchor.nextSibling);
    else owp.tbl.insertBefore(copy, trs[0] ?? null);
    placed.set(after, copy);
    heightDelta += cellHeight(copy);
    const cells = findDirectCells(copy).map((cell) => {
      const span = findChild(cell, 'cellSpan');
      return { colSpan: Number(span?.getAttribute('colSpan') ?? 1) || 1, rowSpan: 1, blocks: owpmlBlocks(find(cell, 'subList') ?? cell), tc: cell };
    });
    carryRow(cells, row, label);
    out.applied.rowsAdded++;
  }
  for (const tr of removed) {
    heightDelta -= cellHeight(tr);
    owp.tbl.removeChild(tr);
    out.applied.rowsRemoved++;
  }
  if (structural) renumberRows(owp.tbl, heightDelta);
  if (owp.caption && edited.caption) carry(owp.caption, edited.caption, `${where} > table caption`, out);
  else if (edited.caption && !owp.caption)
    out.gaps.push({ kind: 'structure', where, detail: `a table label ("${snippet(blocksText(edited.caption))}") added here is not in the .hwpx` });
}

/** One declaration of an element's own style attribute, or '' when it has none. */
function declared(el: Element, property: string): string {
  const style = el.getAttribute('style') ?? '';
  return (new RegExp(`(?:^|;)\\s*${property}\\s*:\\s*([^;]+)`, 'i').exec(style)?.[1] ?? '').trim();
}

/**
 * A cell's height and inner margins as the edit states them on its <td>, written into the cell when they differ:
 * hp:cellSz height, the least height the row may have, as a td's height is; and hp:cellMargin from its padding,
 * with hasMargin set so the cell's own margins are the ones used. Only lengths that convert exactly are carried;
 * `auto` or a percentage leaves the cell as it was. Returns whether the cell changed.
 */
function carryCellBox(tc: Element, td: Element): boolean {
  let changed = false;
  const near = (a: number, b: number) => Math.abs(a - b) <= 30;
  const height = cssLengthToHwpUnit(declared(td, 'height'));
  const size = findChild(tc, 'cellSz');
  if (size && height > 0 && !near(height, Number(size.getAttribute('height')) || 0)) {
    size.setAttribute('height', String(height));
    changed = true;
  }
  const padding = declared(td, 'padding').split(/\s+/).filter(Boolean);
  if (padding.length) {
    const values = padding.map((v) => (/^0+(\.0+)?$/.test(v) ? 0 : cssLengthToHwpUnit(v)));
    if (values.every((v, i) => v > 0 || /^0/.test(padding[i]))) {
      const [top, right = top, bottom = top, left = right] = values;
      const margin = findChild(tc, 'cellMargin');
      // The margins 한글 applies now (svg-utils.ts cellMarginHu: the cell's own with hasMargin="1", else the table's);
      // a padding that differs from them is the cell's own margin from now on.
      const sides = ['left', 'right', 'top', 'bottom'] as const;
      const current = sides.map((side) => cellMarginHu(tc, side));
      const wanted = [left, right, top, bottom];
      if (margin && wanted.some((v, i) => !near(v, current[i]))) {
        // A padding printed from the cell's own value (to 0.01 mm) reads back a unit off it: that value stays exact.
        const own = sides.map((side) => Number(margin.getAttribute(side)));
        sides.forEach((side, i) => margin.setAttribute(side, String(Number.isFinite(own[i]) && near(wanted[i], own[i]) ? own[i] : wanted[i])));
        tc.setAttribute('hasMargin', '1');
        changed = true;
      }
    }
  }
  return changed;
}

/** Every cell's row address from the row it now sits in, the table's row count, and its height. */
function renumberRows(tbl: Element, heightDelta: number): void {
  const trs = children(tbl, 'tr');
  trs.forEach((tr, r) => {
    for (const cell of findDirectCells(tr)) findChild(cell, 'cellAddr')?.setAttribute('rowAddr', String(r));
  });
  tbl.setAttribute('rowCnt', String(trs.length));
  const sz = findChild(tbl, 'sz');
  if (sz && heightDelta) sz.setAttribute('height', String(Math.max(0, (Number(sz.getAttribute('height')) || 0) + heightDelta)));
}

/**
 * A table the edit added, made from one of the original's tables with the same grid: a copy of it in a paragraph
 * of its own after `after`, holding only the table. The grid has to match the edit's — every row the same cells
 * with the same spans, or at least every row of the edit a row of the model has, merge-free — because the cells'
 * widths, borders and fills all come from the model; none of that can be read off the HTML.
 */
function cloneTable(after: Element, edited: TableBlock, out: Carry): OwpTableBlock | null {
  const grid = (rows: Array<Array<{ colSpan: number; rowSpan: number }>>) => rows.map(rowShape).join('/');
  const want = grid(edited.rows);
  const models = (out.models ?? []).filter((m) => m.tbl.parentNode && localName(m.tbl.parentNode as Element) === 'run');
  const shapes = new Set(edited.rows.map(rowShape));
  const model =
    models.find((m) => grid(m.rows) === want) ??
    models.find((m) => m.rows.every((r) => r.every((c) => c.rowSpan === 1)) && [...shapes].every((s) => m.rows.some((r) => rowShape(r) === s)));
  if (!model) return null;
  const doc = after.ownerDocument!;
  const para = model.para.cloneNode(false) as Element;
  para.setAttribute('pageBreak', '0');
  para.setAttribute('columnBreak', '0');
  const run = (model.tbl.parentNode as Element).cloneNode(false) as Element;
  const tbl = model.tbl.cloneNode(true) as Element;
  // Every drawing object carries an instance id of its own.
  if (out.objectIds)
    for (const object of [tbl, ...findAllObjects(tbl)]) if (object.hasAttribute('id')) object.setAttribute('id', String(out.objectIds.next++));
  run.appendChild(tbl);
  run.appendChild(element(doc, 't'));
  para.appendChild(run);
  after.parentNode!.insertBefore(para, after.nextSibling);
  return owpmlTable(tbl, para);
}

/** The columns a grid spans: cells placed in order, a merged cell taking its place in the rows below. */
function gridColumns(rows: Array<Array<{ colSpan: number; rowSpan: number }>>): { columns: number; places: Array<Array<{ row: number; col: number }>> } {
  const taken: boolean[][] = [];
  let columns = 0;
  const places = rows.map((row, r) => {
    let c = 0;
    return row.map((cell) => {
      while (taken[r]?.[c]) c++;
      const at = { row: r, col: c };
      for (let i = r; i < r + Math.max(1, cell.rowSpan); i++) for (let j = c; j < c + Math.max(1, cell.colSpan); j++) (taken[i] ??= [])[j] = true;
      c += Math.max(1, cell.colSpan);
      columns = Math.max(columns, c);
      return at;
    });
  });
  return { columns, places };
}

/** The column widths an HTML table states (its <colgroup>), in HWPUNIT, when there is one for every column. */
function statedWidths(edited: TableBlock, columns: number): number[] | null {
  let table: Node | null = edited.rows.flat().find((c) => c.el)?.el ?? null;
  while (table && !(table.nodeType === 1 && (table as Element).tagName.toLowerCase() === 'table')) table = table.parentNode;
  if (!table) return null;
  const cols = Array.from((table as Element).getElementsByTagName('col')).filter((col) => {
    for (let n = col.parentNode; n; n = n.parentNode) if (n.nodeType === 1 && (n as Element).tagName.toLowerCase() === 'table') return n === table;
    return false;
  });
  const widths = cols.flatMap((col) => Array(Math.max(1, Number(col.getAttribute('span')) || 1)).fill(cssLengthToHwpUnit(declared(col, 'width'))) as number[]);
  return widths.length === columns && widths.every((w) => w > 0) ? widths : null;
}

/**
 * A table the edit added whose grid no table of the original has: built cell by cell. Its look is the original's:
 * the table's own settings (position, margins, border) from its nearest table (the same number of columns, else the
 * closest), each cell a copy of a cell of the background the edit gives it (that table's, else the document's, else
 * its first cell: border, fill, margins and paragraph shape) emptied for the edit's text. The columns are as wide as the edit's <colgroup> states, else the model's width shared out; the
 * text, heights and paddings are carried as for any table (carryTable). Null when the original has no table at all.
 */
function buildTable(after: Element, edited: TableBlock, out: Carry): OwpTableBlock | null {
  const models = (out.models ?? []).filter((m) => m.tbl.parentNode && localName(m.tbl.parentNode as Element) === 'run' && children(m.tbl, 'tr').length);
  if (!models.length || !edited.rows.length) return null;
  const { columns, places } = gridColumns(edited.rows);
  if (!columns) return null;
  const model = models.reduce((best, m) => (Math.abs(gridColumns(m.rows).columns - columns) < Math.abs(gridColumns(best.rows).columns - columns) ? m : best), models[0]);
  const template = findDirectCells(children(model.tbl, 'tr')[0])[0];
  if (!template) return null;
  // Each cell is a copy of a cell with the background the edit gives it (none for most): the model's own first, else
  // any table's of the document, else the model's first cell. Its border and margins come with it.
  const fillOf = (tc: Element) => out.cellFills?.get(tc.getAttribute('borderFillIDRef') ?? '') ?? null;
  const cellsOf = (tbl: Element) => children(tbl, 'tr').flatMap((tr) => findDirectCells(tr));
  const modelCells = cellsOf(model.tbl);
  const otherCells = models.filter((m) => m !== model).flatMap((m) => cellsOf(m.tbl));
  const templateFor = (td: Element | undefined): Element => {
    if (!out.cellFills) return template;
    const wanted = cellBackground(td);
    return modelCells.find((tc) => fillOf(tc) === wanted) ?? otherCells.find((tc) => fillOf(tc) === wanted) ?? template;
  };
  const doc = after.ownerDocument!;
  const modelWidth = Number(findChild(model.tbl, 'sz')?.getAttribute('width')) || 0;
  const widths = statedWidths(edited, columns) ?? Array(columns).fill(Math.max(1000, Math.round((modelWidth || 42000) / columns)));
  const rowHeight = Number(findChild(template, 'cellSz')?.getAttribute('height')) || 1000;

  const tbl = model.tbl.cloneNode(false) as Element;
  for (const child of Array.from(model.tbl.children)) if (!['tr', 'cellzoneList', 'caption'].includes(localName(child))) tbl.appendChild(child.cloneNode(true));
  tbl.setAttribute('rowCnt', String(edited.rows.length));
  tbl.setAttribute('colCnt', String(columns));
  const sz = findChild(tbl, 'sz');
  if (sz) {
    sz.setAttribute('width', String(widths.reduce((a, b) => a + b, 0)));
    sz.setAttribute('height', String(rowHeight * edited.rows.length));
  }
  edited.rows.forEach((row, r) => {
    const tr = element(doc, 'tr');
    row.forEach((cell, c) => {
      const { col } = places[r][c];
      const colSpan = Math.max(1, cell.colSpan);
      const rowSpan = Math.max(1, cell.rowSpan);
      const tc = templateFor(cell.el).cloneNode(true) as Element;
      findChild(tc, 'cellAddr')?.setAttribute('colAddr', String(col));
      findChild(tc, 'cellAddr')?.setAttribute('rowAddr', String(r));
      findChild(tc, 'cellSpan')?.setAttribute('colSpan', String(colSpan));
      findChild(tc, 'cellSpan')?.setAttribute('rowSpan', String(rowSpan));
      const size = findChild(tc, 'cellSz');
      size?.setAttribute('width', String(widths.slice(col, col + colSpan).reduce((a, b) => a + b, 0)));
      size?.setAttribute('height', String(rowHeight * rowSpan));
      // One empty paragraph in the template cell's paragraph and character shape, for the edit's text.
      const sub = find(tc, 'subList') ?? tc;
      const paras = children(sub, 'p');
      paras.slice(1).forEach((p) => sub.removeChild(p));
      const first = paras[0];
      if (first) {
        for (const child of Array.from(first.children)) if (localName(child) !== 'run' || child !== children(first, 'run')[0]) first.removeChild(child);
        const run = children(first, 'run')[0];
        if (run) {
          for (const child of Array.from(run.children)) run.removeChild(child);
          run.appendChild(element(doc, 't'));
        }
      }
      tr.appendChild(tc);
    });
    tbl.appendChild(tr);
  });
  if (out.objectIds) for (const object of [tbl, ...findAllObjects(tbl)]) if (object.hasAttribute('id')) object.setAttribute('id', String(out.objectIds.next++));
  const para = model.para.cloneNode(false) as Element;
  para.setAttribute('pageBreak', '0');
  para.setAttribute('columnBreak', '0');
  const run = (model.tbl.parentNode as Element).cloneNode(false) as Element;
  run.appendChild(tbl);
  run.appendChild(element(doc, 't'));
  para.appendChild(run);
  after.parentNode!.insertBefore(para, after.nextSibling);
  return owpmlTable(tbl, para);
}

const OBJECTS = new Set(['tbl', 'pic', 'rect', 'ellipse', 'line', 'arc', 'polygon', 'curve', 'connectLine', 'container', 'ole', 'equation', 'textart']);
function findAllObjects(root: Element): Element[] {
  const out: Element[] = [];
  const walk = (el: Element) => {
    for (const child of Array.from(el.children)) {
      if (OBJECTS.has(ln(child))) out.push(child);
      walk(child);
    }
  };
  walk(root);
  return out;
}

/** The highest drawing-object id in these sections, plus one. */
export function nextObjectId(roots: Element[]): number {
  let max = 0;
  for (const root of roots) for (const object of findAllObjects(root)) max = Math.max(max, Number(object.getAttribute('id')) || 0);
  return max + 1;
}

/** Every table of a block list, nested ones included, in document order. */
export function allTables(blocks: OwpBlock[]): OwpTableBlock[] {
  const out: OwpTableBlock[] = [];
  for (const block of blocks) {
    if (block.kind !== 'table') continue;
    out.push(block);
    for (const row of block.rows) for (const cell of row) out.push(...allTables(cell.blocks));
  }
  return out;
}

const snippet = (text: string) => text.replace(/\s+/g, ' ').trim().slice(0, 60);
const blocksText = (blocks: Block[]) => blocks.map((b) => (b.kind === 'para' ? b.text : '')).join(' ');

/** Where two block lists stop describing the same document, or null when they agree. */
export function compareBlocks(a: Block[], b: Block[], where = 'document'): string | null {
  if (a.length !== b.length) return `${where}: ${a.length} block(s) on one side, ${b.length} on the other`;
  for (let i = 0; i < a.length; i++) {
    if (a[i].kind !== b[i].kind) return `${where} block ${i + 1}: ${a[i].kind} against ${b[i].kind}`;
    if (a[i].kind === 'para') {
      if ((a[i] as ParaBlock).text !== (b[i] as ParaBlock).text)
        return `${where} block ${i + 1}: "${snippet((a[i] as ParaBlock).text)}" against "${snippet((b[i] as ParaBlock).text)}"`;
      continue;
    }
    const x = a[i] as TableBlock;
    const y = b[i] as TableBlock;
    if (x.rows.length !== y.rows.length) return `${where} block ${i + 1}: ${x.rows.length} row(s) against ${y.rows.length}`;
    for (let r = 0; r < x.rows.length; r++) {
      if (x.rows[r].length !== y.rows[r].length) return `${where} block ${i + 1} row ${r + 1}: ${x.rows[r].length} cell(s) against ${y.rows[r].length}`;
      for (let c = 0; c < x.rows[r].length; c++) {
        const cell = compareBlocks(x.rows[r][c].blocks, y.rows[r][c].blocks, `${where} block ${i + 1} row ${r + 1} cell ${c + 1}`);
        if (cell) return cell;
      }
    }
    if (!!x.caption !== !!y.caption) return `${where} block ${i + 1}: caption on one side only`;
    if (x.caption && y.caption) {
      const cap = compareBlocks(x.caption, y.caption, `${where} block ${i + 1} caption`);
      if (cap) return cap;
    }
  }
  return null;
}

/** Every paragraph block of a block tree, in document order; captions come before rows, as in the HTML. */
export function flatParagraphs(blocks: OwpBlock[]): OwpParaBlock[];
export function flatParagraphs(blocks: Block[]): ParaBlock[];
export function flatParagraphs(blocks: Array<OwpBlock | Block>): Array<OwpParaBlock | ParaBlock> {
  const out: Array<OwpParaBlock | ParaBlock> = [];
  for (const block of blocks) {
    if (block.kind === 'para') out.push(block);
    else {
      if (block.caption) out.push(...flatParagraphs(block.caption as Block[]));
      for (const row of block.rows) for (const cell of row) out.push(...flatParagraphs(cell.blocks as Block[]));
    }
  }
  return out;
}
