import { localName, children, find, findChild } from '../renderer/svg-utils.js';
import { findDirectTables, findDirectCells } from '../renderer/svg-table.js';
import { mapPuaStringToUnicode } from '../hwp/hwp-section.js';
import { HP_NS } from './line-layout.js';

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
}

/** A picture the edited HTML carries, as the HTML described it. */
export interface HtmlPicture {
  /** Its `src`, which must be a data: URI: nothing is fetched to build a document. */
  src: string;
  /** Its drawn size in HWPUNIT, from the style the HTML gives it, or 0 when it states none. */
  width: number;
  height: number;
}

/** A run of text the HTML renderer emits as one <p>, or one table. Containers nest: section → table → cell. */
type Block = ParaBlock | TableBlock;
/** `pictures` is set when the block was read from HTML; the OWPML side has its pictures in the document. */
interface ParaBlock { kind: 'para'; text: string; images: number; pictures?: HtmlPicture[] }
interface TableBlock { kind: 'table'; rows: Cell[][]; caption: Block[] | null }
interface Cell { colSpan: number; rowSpan: number; blocks: Block[] }

/** The OWPML side keeps the elements each block was read from, so a change can be written back into them. */
export interface OwpParaBlock { kind: 'para'; text: string; images: number; para: Element; parts: InlinePart[]; chunkIndex: number; chunkCount: number }
interface OwpTableBlock { kind: 'table'; rows: OwpCell[][]; caption: OwpBlock[] | null; tbl: Element; para: Element }
export type OwpBlock = OwpParaBlock | OwpTableBlock;
interface OwpCell { colSpan: number; rowSpan: number; blocks: OwpBlock[] }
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
          const text = mapPuaStringToUnicode(node.textContent || '');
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
        blocks: owpmlBlocks(sub ?? cell)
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

const BLOCK_TAGS = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'dt', 'dd', 'figcaption', 'pre', 'blockquote']);
const TRANSPARENT = new Set(['div', 'section', 'article', 'main', 'figure', 'ul', 'ol', 'dl', 'header', 'footer', 'span', 'a', 'nav', 'aside']);
const SKIPPED = new Set(['colgroup', 'col', 'style', 'script', 'link', 'meta', 'title', 'head']);

export function htmlBlocks(container: Element): Block[] {
  const out: Block[] = [];
  for (const child of Array.from(container.children)) {
    const tag = child.tagName.toLowerCase();
    if (SKIPPED.has(tag)) continue;
    if (tag === 'table') out.push(htmlTable(child));
    else if (BLOCK_TAGS.has(tag)) out.push(htmlPara(child));
    else if (TRANSPARENT.has(tag)) {
      // A wrapper holding blocks is walked through; one holding only text is a paragraph of its own, so what
      // was written outside a <p> is still seen rather than lost.
      const inner = htmlBlocks(child);
      if (inner.length) out.push(...inner);
      else if (htmlText(child).trim() || child.getElementsByTagName('img').length) out.push(htmlPara(child));
    } else out.push(htmlPara(child));
  }
  return out;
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
              blocks: htmlBlocks(cell)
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
  const images = Array.from(el.getElementsByTagName('img'));
  return { kind: 'para', text: htmlText(el), images: images.length, pictures: images.map(htmlPicture) };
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
    height: cssLengthToHwpUnit(declared('height') || `${img.getAttribute('height') ?? ''}px`)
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
  return out.replace(/​/g, '').replace(/ /g, ' ');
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

/** The nodes `text` becomes inside a run: text, with a line break or a tab of its own for each. */
function textNodes(doc: Document, text: string): Node[] {
  const out: Node[] = [];
  for (const piece of text.split(/(\n|\t)/)) {
    if (!piece) continue;
    if (piece === '\n') out.push(element(doc, 'lineBreak'));
    else if (piece === '\t') out.push(element(doc, 'tab'));
    else {
      const t = element(doc, 't');
      t.appendChild(doc.createTextNode(piece));
      out.push(t);
    }
  }
  return out;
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
}

/**
 * Walk the two block lists together and write the differences into the OWPML. Matched tables are walked into
 * cell by cell; everything with no counterpart is applied where it can be and reported where it cannot.
 */
export function carry(owp: OwpBlock[], edited: Block[], where: string, out: Carry): void {
  const steps = align(owp, edited);
  // Additions come after the changes, so a split paragraph's clone goes after the paragraph it came from.
  const later: Array<{ model: Element; blocks: ParaBlock[] }> = [];
  const pushAdd = (model: Element, block: ParaBlock) => {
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
      if (b.kind === 'table') {
        out.gaps.push({ kind: 'table', where, detail: `a table of ${b.rows.length} row(s) added here is not in the .hwpx` });
        continue;
      }
      const model = step.after >= 0 ? owp[step.after] : owp.find((x) => x.kind === 'para');
      if (!model) {
        out.gaps.push({ kind: 'paragraph', where, detail: `no paragraph to take the shape of: "${snippet(b.text)}" is not in the .hwpx` });
        continue;
      }
      pushAdd(model.para, b);
      continue;
    }
    const a = owp[step.a];
    const b = edited[step.b];
    if (a.kind === 'table' && b.kind === 'table') {
      carryTable(a, b, where, out);
      continue;
    }
    if (a.kind !== 'para' || b.kind !== 'para') continue; // align never pairs these; kept for safety.
    // Pictures the edit put in this paragraph that the original did not have. The original's own are left
    // alone, so only the surplus is added, newest last.
    for (const picture of (b.pictures ?? []).slice(a.images)) takePicture(a.para, picture, where, out);
    if (a.text === b.text) continue;
    if (a.chunkCount > 1) {
      out.gaps.push({ kind: 'paragraph', where, detail: `changed text around a table inside one paragraph: "${snippet(b.text)}"` });
      continue;
    }
    writeText(a, b.text);
    out.applied.changed++;
  }
  for (const { model, blocks } of later) {
    let at = model;
    for (const block of blocks) {
      at = cloneParagraph(at, block.text);
      out.applied.added++;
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
  if (picture.width <= 0 || picture.height <= 0) {
    out.gaps.push({ kind: 'image', where, detail: 'an image states no size in a unit that converts exactly (mm, pt or px), so it is not in the .hwpx' });
    return;
  }
  out.pictures.push({ para, where, picture });
}

function carryTable(owp: OwpTableBlock, edited: TableBlock, where: string, out: Carry): void {
  const rows = Math.min(owp.rows.length, edited.rows.length);
  if (owp.rows.length !== edited.rows.length)
    out.gaps.push({
      kind: 'structure',
      where,
      detail: `table rows differ (${owp.rows.length} in the original, ${edited.rows.length} now); the extra rows are not in the .hwpx`
    });
  for (let r = 0; r < rows; r++) {
    const cells = Math.min(owp.rows[r].length, edited.rows[r].length);
    if (owp.rows[r].length !== edited.rows[r].length)
      out.gaps.push({ kind: 'structure', where, detail: `row ${r + 1} has ${owp.rows[r].length} cell(s) in the original and ${edited.rows[r].length} now` });
    for (let c = 0; c < cells; c++) carry(owp.rows[r][c].blocks, edited.rows[r][c].blocks, `${where} > table row ${r + 1} cell ${c + 1}`, out);
  }
  if (owp.caption && edited.caption) carry(owp.caption, edited.caption, `${where} > table caption`, out);
  else if (edited.caption && !owp.caption)
    out.gaps.push({ kind: 'structure', where, detail: `a table label ("${snippet(blocksText(edited.caption))}") added here is not in the .hwpx` });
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
export function flatParagraphs(blocks: OwpBlock[]): OwpParaBlock[] {
  const out: OwpParaBlock[] = [];
  for (const block of blocks) {
    if (block.kind === 'para') out.push(block);
    else {
      if (block.caption) out.push(...flatParagraphs(block.caption));
      for (const row of block.rows) for (const cell of row) out.push(...flatParagraphs(cell.blocks));
    }
  }
  return out;
}
