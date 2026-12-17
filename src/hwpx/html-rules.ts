import { cssLengthToHwpUnit } from './html-apply.js';

// The shape of HTML that can be written back out as HWPX.
//
// renderToHtml produces the document and html-apply.ts reads it back, so the rules live here, between them,
// rather than in whatever edits the HTML in the middle. They are not a style guide: every rule below is
// something hwpx/html-apply.ts demonstrably cannot carry, taken from what that writer actually reads.
//
// What the writer reads from the HTML is the block structure (which paragraphs, which tables, which rows and
// cells), each paragraph's text, its line breaks and its pictures, and — through the host's measurement — the
// computed style each paragraph was shown in (fonts, sizes, colours, alignment, line spacing; format-apply.ts).
// Borders, fills and column widths come from the original's own OWPML. Formatting is read as the browser
// computed it, so any CSS that styles text can be carried, and there is no rule here about colours or units of
// length: a rule about them would be invented, not derived.
//
// Two things the renderer itself emits look like layout CSS and are not flagged, because they do have an OWPML
// counterpart: the flex row a LEFT or RIGHT table caption sits in (hp:caption keeps its side), and the
// background image of a cell fill (hc:imgBrush). The library's own output passes this check, which is the only
// way to know the rules describe the format rather than a preference.

/** Something in the HTML that cannot be written back, and what to do instead. */
export interface HtmlViolation {
  /** Where it is: the block path, and enough of the text to find it by. */
  where: string;
  /** What was found. */
  what: string;
  /** Why it cannot be carried into the document. */
  why: string;
  /** What to write instead. */
  instead: string;
}

/** Elements whose content the writer cannot read at all: there is no text in them for it to carry. */
const OPAQUE = new Set(['svg', 'canvas', 'iframe', 'video', 'audio', 'object', 'embed', 'input', 'select', 'textarea', 'button', 'map']);
/** Elements that are a paragraph of the document. */
const PARAGRAPH = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'dt', 'dd', 'figcaption', 'pre', 'blockquote']);
/** Elements that are a block of their own, so none of them may sit inside a paragraph. */
const BLOCK = new Set([...PARAGRAPH, 'table', 'div', 'section', 'article', 'main', 'figure', 'ul', 'ol', 'dl', 'header', 'footer', 'nav', 'aside', 'hr']);
/** Never read, and never a fault. */
const IGNORED = new Set(['style', 'script', 'link', 'meta', 'title', 'head', 'colgroup', 'col', 'base']);

/** Layout the document model has no way to express, so what it would do is not what the preview shows. */
const UNCARRIED_LAYOUT: Array<{ property: string; values?: RegExp; why: string; instead: string }> = [
	{
		property: 'display',
		values: /^(inline-)?(flex|grid)$/,
		why: 'a document lays blocks out one after another; it has no row or grid of its own',
		instead: 'put the blocks in the order they should read, or use a table when the layout is a grid'
	},
	{
		property: 'position',
		values: /^(absolute|fixed|sticky)$/,
		why: 'a document positions a block in the text flow, not against the page',
		instead: 'leave the block in the flow; a picture that must sit apart belongs in its own paragraph'
	},
	{ property: 'float', values: /^(left|right)$/, why: 'text cannot be made to wrap beside a floated block', instead: 'put the block in its own paragraph' },
	{ property: 'transform', why: 'a document cannot rotate or scale a block', instead: 'write the content the way it should appear' },
	{ property: 'column-count', why: 'columns are a property of a whole section, not of one block', instead: 'write the content as one column' },
	{ property: 'columns', why: 'columns are a property of a whole section, not of one block', instead: 'write the content as one column' }
];

/** The renderer's own flex row for a side caption, which hp:caption carries. */
const hasClass = (el: Element, name: string) => (el.getAttribute('class') ?? '').split(/\s+/).includes(name);

function declaration(el: Element, property: string): string {
  const style = el.getAttribute('style') ?? '';
  const match = new RegExp(`(?:^|;)\\s*${property}\\s*:\\s*([^;]+)`, 'i').exec(style);
  return (match?.[1] ?? '').trim().toLowerCase();
}

const tag = (el: Element) => el.tagName.toLowerCase();
const snippet = (el: Element) => (el.textContent ?? '').replace(/[\s​]+/g, ' ').trim().slice(0, 40);

/**
 * Everything in `root` that cannot be written back out, in document order.
 *
 * `root` is a document's `<article>`, its `<body>`, or any element: a caller checking only what an edit added
 * passes that part. An empty list means the writer can carry all of it.
 */
export function checkHtmlElement(root: Element): HtmlViolation[] {
  const out: HtmlViolation[] = [];
  const walk = (el: Element, path: string, insideParagraph: boolean) => {
    const name = tag(el);
    if (IGNORED.has(name)) return;

    if (OPAQUE.has(name)) {
      out.push({
        where: path,
        what: `<${name}>`,
        why: 'a document carries text, tables and pictures; there is nothing in this element it can hold',
        instead: name === 'svg' || name === 'canvas' ? 'write the picture as an <img> with a data: URI' : 'write the content as text, a table, or a picture'
      });
      return;
    }

    if (insideParagraph && BLOCK.has(name)) {
      out.push({
        where: path,
        what: `<${name}> inside a paragraph`,
        why: 'one paragraph of the document is one paragraph element; a block inside one has nowhere to go',
        instead: name === 'table' ? 'put the table between paragraphs, not inside one' : 'close the paragraph and write the next one after it'
      });
    }

    // Layout with no counterpart in the document model. The renderer's own side-caption row is the exception:
    // it is a flex row here and an hp:caption on the table's own side there.
    if (!hasClass(el, 'hwp-captioned'))
      for (const rule of UNCARRIED_LAYOUT) {
        const value = declaration(el, rule.property);
        if (!value) continue;
        if (rule.values && !rule.values.test(value)) continue;
        out.push({ where: path, what: `${rule.property}: ${value} on <${name}>`, why: rule.why, instead: rule.instead });
      }

    if (name === 'img') out.push(...checkImage(el, path));

    const isParagraph = PARAGRAPH.has(name);
    let index = 0;
    for (const child of Array.from(el.children)) {
      const childName = tag(child);
      const childPath = BLOCK.has(childName) || childName === 'tr' || childName === 'td' || childName === 'th' ? `${path} > ${childName}${BLOCK.has(childName) ? ` ${++index}` : ''}` : path;
      walk(child, childPath, insideParagraph || isParagraph);
    }
    // A paragraph names the text it holds, so anything found in it can be found in the document too.
    if (isParagraph) {
      const text = snippet(el);
      if (text) for (const violation of out) if (violation.where.startsWith(path) && !violation.where.includes('"')) violation.where = violation.where.replace(path, `${path} ("${text}")`);
    }
  };
  walk(root, 'document', false);
  return out;
}

/** What the writer needs of a picture: its own bytes, and a size it can convert exactly. */
function checkImage(el: Element, path: string): HtmlViolation[] {
  const out: HtmlViolation[] = [];
  const src = el.getAttribute('src') ?? '';
  if (!/^data:/i.test(src))
    out.push({
      where: path,
      what: `an image from ${src ? src.slice(0, 50) : 'no source'}`,
      why: 'a document carries a picture inside itself; nothing is fetched while it is written',
      instead: 'embed the picture as a data: URI'
    });
  const width = declaration(el, 'width') || `${el.getAttribute('width') ?? ''}px`;
  const height = declaration(el, 'height') || `${el.getAttribute('height') ?? ''}px`;
  for (const [side, value] of [
    ['width', width],
    ['height', height]
  ] as const)
    if (cssLengthToHwpUnit(value) <= 0)
      out.push({
        where: path,
        what: value.trim() && value.trim() !== 'px' ? `an image ${side} of ${value.trim()}` : `an image with no ${side}`,
        why: 'a document draws a picture at the size it is given, and that size has to convert exactly',
        instead: `give the ${side} in mm, pt or px`
      });
  return out;
}

/**
 * Everything in an HTML document that cannot be written back out.
 *
 * HTML that cannot be parsed is itself the first violation rather than an exception: a caller refusing an edit
 * on this list should be told what is wrong with the markup, not handed something to catch.
 */
export function checkHtml(html: string): HtmlViolation[] {
  let root: Element;
  try {
    root = htmlDocumentRoot(html);
  } catch (error) {
    return [
      {
        where: 'document',
        what: `markup that cannot be parsed (${error instanceof Error ? error.message.slice(0, 120) : 'unknown'})`,
        why: 'the document has to be read before anything in it can be written out',
        instead: 'close every element that needs closing, and leave a void element (<br>, <img>) unclosed'
      }
    ];
  }
  return checkHtmlElement(root);
}

function htmlDocumentRoot(html: string): Element {
  const Parser = (globalThis as unknown as { DOMParser: typeof DOMParser }).DOMParser;
  const wrapped = html.includes('<body') || html.includes('<article') ? html : `<body>${html}</body>`;
  const doc = new Parser().parseFromString(wrapped, 'text/html');
  const root = doc.getElementsByTagName('article')[0] ?? doc.getElementsByTagName('body')[0] ?? doc.documentElement;
  if (!root) throw new Error('no document element');
  return root;
}

/**
 * The mechanical corrections, applied to the HTML text.
 *
 * Only what cannot change the document's meaning is done here. An image sized by its `width`/`height`
 * attributes gets that size as a style instead, in millimetres, which is where the writer looks; a wrapper with
 * no attributes of its own and nothing but blocks inside it is removed, which is what the writer does with it
 * anyway. Everything else in `checkHtml` is left to be reported: a percentage width, a flex row or a linked
 * image cannot be corrected without deciding what was meant, and guessing that is worse than saying so.
 */
export function normalizeHtml(html: string): { html: string; changed: number } {
  let changed = 0;
  // An image's size, from its attributes into its style, in a unit the writer converts exactly.
  let out = html.replace(/<img\b([^>]*)>/gi, (whole, attrs: string) => {
    if (/\bstyle\s*=/.test(attrs)) return whole;
    const px = (name: string) => {
      const value = new RegExp(`\\b${name}\\s*=\\s*"?(\\d+(?:\\.\\d+)?)"?`).exec(attrs)?.[1];
      return value ? Number(value) : 0;
    };
    const w = px('width');
    const h = px('height');
    if (!w || !h) return whole;
    changed++;
    const mm = (value: number) => ((value * 75 * 25.4) / 7200).toFixed(2);
    return `<img${attrs} style="width:${mm(w)}mm;height:${mm(h)}mm">`;
  });
  // A wrapper that says nothing: <div> or <span> with no attributes, holding only blocks.
  const wrapper = /<(div|span)>\s*((?:<(?:p|table|div|ul|ol|h[1-6])\b[\s\S]*?)?)<\/\1>/gi;
  for (let pass = 0; pass < 3; pass++) {
    const next = out.replace(wrapper, (whole, _name: string, inner: string) => {
      if (!inner.trim()) return whole;
      changed++;
      return inner;
    });
    if (next === out) break;
    out = next;
  }
  return { html: out, changed };
}

const MM_PER = { mm: 1, pt: 25.4 / 72, px: 25.4 / 96 } as const;

/**
 * Lay a document's paragraphs out as 한글 does: give a paragraph the smallest size its text has, and its spacing as
 * padding.
 *
 * A line in HWP is as tall as the largest character on it times the line spacing. A browser line is never less than
 * the paragraph's own font size times its line height, and a <p> with no size of its own takes the page's 16px, so
 * every line of text smaller than that came out taller in the browser than in 한글. And 한글 adds one paragraph's
 * spacing below to the next one's spacing above, where a browser collapses the two margins into the larger. The
 * renderer now writes both (html-renderer.ts renderParagraph, paragraphStyle); this does the same for HTML rendered
 * before it, or written by hand.
 *
 * A size is only given to a paragraph that has a line height and whose text is all in spans of a stated size: text
 * of its own would take the paragraph's size, and then the size is not ours to choose. Spacing only moves to padding
 * on a paragraph with no padding, border or background of its own, where padding shows nothing margin would not.
 * Nothing changes what a character looks like.
 */
export function withHangulLineBoxes(html: string): { html: string; changed: number } {
  const cells = withHangulCellBorders(html);
  html = cells.html;
  let changed = cells.changed;
  const sized = /<span\b[^>]*\bstyle\s*=\s*"[^"]*?\bfont-size\s*:\s*([0-9.]+)(mm|pt|px)\b[^"]*"[^>]*>([^<]*)<\/span>/gi;
  const out = html.replace(/<p\b([^>]*)>([\s\S]*?)<\/p>/gi, (whole, attrs: string, inner: string) => {
    const style = /\bstyle\s*=\s*"([^"]*)"/i.exec(attrs);
    if (!style) return whole;
    let css = style[1];
    // The spacing, as padding: only where the paragraph shows no box of its own.
    if (!/(?:^|;)\s*(?:padding-top|padding-bottom|padding|border[a-z-]*|background[a-z-]*|outline)\s*:/i.test(css))
      css = css.replace(/(^|;)(\s*)margin-(top|bottom)(\s*:\s*[0-9.]+(?:mm|pt|px))/gi, '$1$2padding-$3$4');
    if (!/(?:^|;)\s*font-size\s*:/i.test(css) && /(?:^|;)\s*line-height\s*:/i.test(css)) {
      const sizes: number[] = [];
      const rest = inner.replace(sized, (_span, value: string, unit: string, text: string) => {
        const mm = Number(value) * MM_PER[unit.toLowerCase() as keyof typeof MM_PER];
        if (mm > 0 && text.replace(/&#8203;|\u200b/g, '').length > 0) sizes.push(mm);
        return '';
      });
      // What is left may only be the bullet the renderer prefixes, line breaks and spacing.
      const bare = rest
        .replace(/<span\b[^>]*\bclass\s*=\s*"[^"]*\bhwp-bullet\b[^"]*"[^>]*>[^<]*<\/span>/gi, '')
        .replace(/<br\s*\/?>/gi, '')
        .replace(/&nbsp;|&#160;|&#8203;|\u200b/g, '')
        .trim();
      if (sizes.length && !bare.length) css = `font-size:${Math.min(...sizes).toFixed(2)}mm;${css}`;
    }
    if (css === style[1]) return whole;
    changed++;
    return `<p${attrs.replace(style[0], `style="${css}"`)}>${inner}</p>`;
  });
  return { html: out, changed };
}

/** Marks the stylesheet withHangulCellBorders adds; present once a document has been through it. */
export const CELL_BORDERS_STYLE_ID = 'hwp-cell-borders';

/**
 * Draw table cell borders without taking room from the cell's text, as 한글 does.
 *
 * 한글 sets a cell's text in the cell's width less its margins; its border lines take nothing. A browser takes a
 * collapsed border out of the cells beside it, and draws even a 0.12mm line at least one device pixel wide, so every
 * bordered cell had about 2px less room than in 한글 (at 100%; another amount at another pixel density) and its lines
 * could break earlier. Here the cells' own borders stay in their style, for anything that reads them, and a
 * stylesheet sets them to none and draws the lines over the cells instead.
 *
 * Every line is drawn once, by one cell, or two copies rounded to different pixels show as a double-weight line: a
 * cell draws its top and left edges, and its bottom and right ones only on the table's own edge. An edge two cells
 * share takes the heavier of the two borders, as the collapsed border did; so the cells' grid (rows, spans) is
 * worked out for every table, nested ones included.
 */
export function withHangulCellBorders(html: string): { html: string; changed: number } {
  if (html.includes(`id="${CELL_BORDERS_STYLE_ID}"`) || !/<td\b/i.test(html)) return { html, changed: 0 };
  interface Cell { start: number; end: number; attrs: string; row: number; col: number; rows: number; cols: number; border: Record<Side, string | null> }
  type Side = 'top' | 'right' | 'bottom' | 'left';
  const SIDES: Side[] = ['top', 'right', 'bottom', 'left'];
  const mm = (value: string | null) => {
    const m = value ? /^([0-9.]+)(mm|pt|px)\b/.exec(value) : null;
    return m ? Number(m[1]) * (m[2] === 'mm' ? 1 : m[2] === 'pt' ? 25.4 / 72 : 25.4 / 96) : 0;
  };
  const borderOf = (attrs: string, side: Side): string | null => {
    const style = /\bstyle\s*=\s*"([^"]*)"/i.exec(attrs)?.[1] ?? '';
    const value = new RegExp(`(?:^|;)\\s*border-${side}\\s*:\\s*([^;]+)`, 'i').exec(style)?.[1]?.trim() ?? null;
    return value && mm(value) > 0 && !/\b(?:none|hidden)\b/i.test(value) ? value : null;
  };
  const span = (attrs: string, name: string) => Math.max(1, Number(new RegExp(`\\b${name}\\s*=\\s*"?(\\d+)`, 'i').exec(attrs)?.[1] ?? 1));
  // Every table's cells in their grid, nested tables on a stack of their own.
  const tables: Cell[][] = [];
  const stack: Array<{ rows: Cell[][]; cells: Cell[] }> = [];
  for (const m of html.matchAll(/<(\/?)(table|tr|td|th)\b([^>]*)>/gi)) {
    const [whole, close, tag, attrs] = m;
    const name = tag.toLowerCase();
    if (name === 'table' && !close) stack.push({ rows: [], cells: [] });
    else if (name === 'table' && close) {
      const t = stack.pop();
      if (!t) continue;
      const taken: boolean[][] = [];
      t.rows.forEach((row, r) => {
        let c = 0;
        for (const cell of row) {
          while (taken[r]?.[c]) c++;
          cell.row = r;
          cell.col = c;
          for (let i = r; i < r + cell.rows; i++) for (let j = c; j < c + cell.cols; j++) (taken[i] ??= [])[j] = true;
          c += cell.cols;
        }
      });
      tables.push(t.cells);
    } else if (name === 'tr' && !close) stack.at(-1)?.rows.push([]);
    else if ((name === 'td' || name === 'th') && !close) {
      const t = stack.at(-1);
      const row = t?.rows.at(-1);
      if (!t || !row) continue;
      const cell: Cell = { start: m.index!, end: m.index! + whole.length, attrs, row: 0, col: 0, rows: span(attrs, 'rowspan'), cols: span(attrs, 'colspan'),
        border: { top: borderOf(attrs, 'top'), right: borderOf(attrs, 'right'), bottom: borderOf(attrs, 'bottom'), left: borderOf(attrs, 'left') } };
      row.push(cell);
      t.cells.push(cell);
    }
  }
  const heavier = (a: string | null, b: string | null) => (mm(b) > mm(a) ? b : a);
  const edits: Array<{ start: number; end: number; text: string }> = [];
  for (const cells of tables) {
    const rows = Math.max(0, ...cells.map((c) => c.row + c.rows));
    const cols = Math.max(0, ...cells.map((c) => c.col + c.cols));
    for (const cell of cells) {
      // An edge shared with the cell above or to the left takes the heavier border of the two.
      const above = cells.filter((o) => o.row + o.rows === cell.row && o.col < cell.col + cell.cols && o.col + o.cols > cell.col);
      const before = cells.filter((o) => o.col + o.cols === cell.col && o.row < cell.row + cell.rows && o.row + o.rows > cell.row);
      const draw: Record<Side, string | null> = {
        top: above.reduce((w, o) => heavier(w, o.border.bottom), cell.border.top),
        left: before.reduce((w, o) => heavier(w, o.border.right), cell.border.left),
        bottom: cell.row + cell.rows >= rows ? cell.border.bottom : null,
        right: cell.col + cell.cols >= cols ? cell.border.right : null
      };
      const own = SIDES.some((side) => cell.border[side]);
      if (!own && !SIDES.some((side) => draw[side])) continue;
      // A double line as 한글 draws it: two thin lines over 5/3 of the border's width (as the SVG renderer draws it),
      // and never under the 3px a browser needs to show two lines at all; below that it drew one thick line. Drawn
      // over the cells, the width takes no room.
      const drawn = (value: string) => {
        if (!/\bdouble\b/i.test(value)) return { value, width: `${mm(value).toFixed(2)}mm` };
        const width = `max(${((mm(value) * 5) / 3).toFixed(2)}mm,3px)`;
        return { value: value.replace(/^[0-9.]+(?:mm|pt|px)\b/, width), width };
      };
      const vars = SIDES.filter((side) => draw[side]).flatMap((side) => {
        const d = drawn(draw[side]!);
        return [`--hwp-b${side[0]}:${d.value}`, `--hwp-b${side[0]}w:${d.width}`];
      });
      const style = /\bstyle\s*=\s*"([^"]*)"/i.exec(cell.attrs);
      const css = [...(style ? [style[1].replace(/;?\s*$/, '')] : []), '--hwp-cell:1', ...vars].filter(Boolean).join(';');
      const attrs = style ? cell.attrs.replace(style[0], () => `style="${css}"`) : `${cell.attrs} style="${css}"`;
      const tag = html.slice(cell.start, cell.start + 3);
      edits.push({ start: cell.start, end: cell.end, text: `${tag}${attrs}>` });
    }
  }
  if (!edits.length) return { html, changed: 0 };
  let out = '';
  let at = 0;
  for (const e of edits.sort((a, b) => a.start - b.start)) {
    out += html.slice(at, e.start) + e.text;
    at = e.end;
  }
  out += html.slice(at);
  // Lines drawn from the same corner of the edge (top and left grow down and right from half a line before it), so a
  // line two tables or a table and its page share is drawn the same way; the table's own bottom and right edges too.
  const css =
    `<style id="${CELL_BORDERS_STYLE_ID}">` +
    `[style*="--hwp-cell"]{position:relative;border-style:none!important}` +
    `[style*="--hwp-cell"]::before{content:'';position:absolute;pointer-events:none;box-sizing:border-box;` +
    `top:calc(var(--hwp-btw,0mm)/-2);left:calc(var(--hwp-blw,0mm)/-2);right:0;bottom:0;` +
    `border-top:var(--hwp-bt,none);border-left:var(--hwp-bl,none)}` +
    `[style*="--hwp-cell"]::after{content:'';position:absolute;pointer-events:none;box-sizing:border-box;` +
    `top:calc(var(--hwp-btw,0mm)/-2);left:calc(var(--hwp-blw,0mm)/-2);right:calc(var(--hwp-brw,0mm)/-2);bottom:calc(var(--hwp-bbw,0mm)/-2);` +
    `border-bottom:var(--hwp-bb,none);border-right:var(--hwp-br,none)}` +
    `</style>`;
  const withCss = /<\/head>/i.test(out) ? out.replace(/<\/head>/i, () => `${css}</head>`) : css + out;
  return { html: withCss, changed: edits.length };
}
