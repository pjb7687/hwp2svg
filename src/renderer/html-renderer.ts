/**
 * HTML renderer: converts HWPX XML DOM into a semantic HTML document.
 *
 * Unlike the SVG renderer, this emits flowing HTML (<p>, <table>, <span>,
 * <img>, <ul>) with inline styles derived from the same caches
 * (charShape / paraShape / borderFill) so the visual result matches HWP
 * as closely as possible while remaining editable / searchable HTML.
 */

import { cssGradation, gradationOf } from './gradient.js';
import type { HwpxDom } from '../hwpx/loader.js';
import type { Caches, CharShapeInfo, ParaShapeInfo, BorderFillInfo } from './svg-types.js';
import {
  hu2mm, attr, intAttr, find, findChild, children, localName, hwpxTextOf,
  fontFamilyWithFallback, isCJK, binDataHref, binDataItemId,
  cellMarginHu,
} from './svg-utils.js';
import { buildCaches, getPageDims } from './svg-cache.js';
import { findDirectTables, findDirectCells } from './svg-table.js';
import { mapPuaStringToUnicode } from '../hwp/hwp-section.js';

export interface HtmlOptions {
  /** Emit a full <!doctype html>... wrapper (default true). */
  full?: boolean;
  /** Title used in <title> when `full` is true. */
  title?: string;
  /** Body class name (default "hwp-doc"). */
  className?: string;
}

// ── Public entry point ──

export function renderToHtml(dom: HwpxDom, options: HtmlOptions = {}): string {
  const caches = buildCaches(dom.header, dom.binData);
  const full = options.full !== false;
  const title = options.title ?? 'HWP Document';
  const className = options.className ?? 'hwp-doc';

  const bodyParts: string[] = [];
  // Page geometry captured from the first section; used both for the CSS
  // "paper" frame and for detecting page breaks inside a section.
  let paperCss: PageCss = {
    pageWmm: 210, pageHmm: 297,
    padTopMm: 15, padRightMm: 20, padBottomMm: 15, padLeftMm: 20,
  };

  for (let i = 0; i < dom.sections.length; i++) {
    const secDoc = dom.sections[i];
    const secRoot = secDoc.documentElement;
    const dims = getPageDims(secRoot);
    if (i === 0) {
      paperCss = {
        pageWmm: dims.pageW,
        pageHmm: dims.pageH,
        padTopMm: dims.contentTop,
        padRightMm: dims.pageW - (dims.contentLeft + dims.contentWidth),
        padBottomMm: dims.pageH - dims.pageBottom,
        padLeftMm: dims.contentLeft,
      };
    } else {
      // Each additional section starts a fresh page.
      bodyParts.push(pageBreakMarker());
    }
    bodyParts.push(...renderSection(secRoot, caches));
  }

  const bodyHtml = bodyParts.filter(Boolean).join('\n');

  if (!full) return bodyHtml;

  return [
    `<!doctype html>`,
    `<html lang="ko">`,
    `<head>`,
    `<meta charset="UTF-8">`,
    `<meta name="generator" content="hwp-to-svg (hwp2html)">`,
    // Line breaks 한글 wrote inside an <hp:t> are in this rendering (hwpx/html-apply.ts RENDERED_BREAKS).
    `<meta name="hwp-line-breaks" content="in-text">`,
    `<title>${escapeHtml(title)}</title>`,
    `<style>${defaultCss(paperCss, className)}</style>`,
    `</head>`,
    `<body>`,
    `<article class="${className}">`,
    bodyHtml,
    `</article>`,
    `</body>`,
    `</html>`,
  ].join('\n');
}

interface PageCss {
  pageWmm: number;
  pageHmm: number;
  padTopMm: number;
  padRightMm: number;
  padBottomMm: number;
  padLeftMm: number;
}

/** Emit a hard page-break marker. On screen it renders as a subtle divider so
 *  users can see where a new page begins; in print it forces a real break. */
function pageBreakMarker(): string {
  return `<div class="hwp-pagebreak" style="break-before:page;page-break-before:always"></div>`;
}

// ── Container rendering (section body or table cell) ──

/** Walk direct <hp:p> and <hp:tbl> children of a container and emit HTML.
 *  Used for table-cell content — no page break detection here. */
function renderContainerChildren(container: Element, caches: Caches): string[] {
  const parts: string[] = [];
  for (const child of Array.from(container.children)) {
    const ln = localName(child);
    if (ln === 'p') {
      parts.push(...renderParagraph(child, caches));
    } else if (ln === 'tbl') {
      parts.push(renderTable(child, caches));
    }
    // secPr, ctrl, and other section-level metadata are skipped.
  }
  return parts;
}

/**
 * Walk a section's top-level content, inserting a page-break marker where the
 * author forced one (`pageBreak="1"`, 쪽 나누기).
 *
 * Pages that HWP's layout merely happened to start (the paragraph's first
 * lineseg `vertpos` drops) are not forced: HTML is reflowed by the browser,
 * and a form is usually filled in or edited after conversion, so those saved
 * positions no longer fall where a page ends. Forcing them left half-empty
 * pages and pushed tables set to split (나눔) onto a new page. The SVG
 * renderer still follows HWP's saved layout page by page.
 */
function renderSection(secRoot: Element, caches: Caches): string[] {
  const parts: string[] = [];

  for (const child of Array.from(secRoot.children)) {
    const ln = localName(child);
    if (ln === 'p') {
      const pbAttr = attr(child, 'pageBreak', '0');
      const forceBreak = pbAttr === '1' || pbAttr.toUpperCase() === 'TRUE';
      if (forceBreak && parts.length > 0) parts.push(pageBreakMarker());

      parts.push(...renderParagraph(child, caches));
    } else if (ln === 'tbl') {
      parts.push(renderTable(child, caches));
    }
  }
  return parts;
}

// ── Paragraph rendering ──

/**
 * Emit HTML for one paragraph. A single HWP paragraph may contain inline
 * tables and pictures. Inline tables are lifted out (HTML tables can't be
 * inside <p>), so we emit a `<p>` for text before the table, then the
 * `<table>`, then a fresh `<p>` for text after.
 */
function renderParagraph(paraEl: Element, caches: Caches): string[] {
  const parts: string[] = [];
  const paraPrIdRef = attr(paraEl, 'paraPrIDRef', attr(paraEl, 'paraPrId', ''));
  const paraShape = paraPrIdRef ? caches.paraShapes.get(paraPrIdRef) : undefined;

  const pStyle = paragraphStyle(paraShape);
  const bulletChar = getBulletChar(paraShape, caches);
  // A paragraph with no text still takes the height of its own character shape
  // in HWP (a thin bar is often a cell holding one empty 1pt paragraph). Without
  // an explicit size the empty <p> inherited the page font and blew such rows up.
  const firstRun = children(paraEl, 'run')[0];
  const firstCs = firstRun ? caches.charShapes.get(attr(firstRun, 'charPrIDRef', '')) : undefined;
  const emptyStyle = firstCs
    ? pStyle.replace(/^ style="/, ` style="font-size:${hu2mm(firstCs.height).toFixed(2)}mm;`)
    : pStyle;

  // A line in HWP is as tall as the largest character on it, times the line spacing. A browser line is never less
  // than the paragraph's own font size times its line height (the strut), and a <p> with no size of its own takes
  // the page's 16px, so every line of smaller text came out taller than 한글 makes it. The paragraph takes the
  // smallest size its text has instead: the strut then stays inside every line and each line's height is its
  // characters', as in HWP.
  const textSizes: number[] = [];
  for (const run of children(paraEl, 'run')) {
    if (!children(run, 't').some((t) => hwpxTextOf(t).replace(/\n/g, '').length > 0)) continue;
    const cs = caches.charShapes.get(attr(run, 'charPrIDRef', attr(run, 'charPrId', '')));
    if (cs && cs.height > 0) textSizes.push(cs.height);
  }
  const textStyle = textSizes.length
    ? pStyle.replace(/^ style="/, ` style="font-size:${hu2mm(Math.min(...textSizes)).toFixed(2)}mm;`)
    : pStyle;

  // Split the paragraph's children into runs of inline content, separated by
  // block-level items (nested tables) that can't sit inside <p>.
  type Chunk =
    | { kind: 'inline'; html: string }
    | { kind: 'table'; el: Element };

  const chunks: Chunk[] = [];
  let inlineBuf: string[] = [];
  const flushInline = () => {
    if (inlineBuf.length > 0) {
      chunks.push({ kind: 'inline', html: inlineBuf.join('') });
      inlineBuf = [];
    }
  };

  for (const child of Array.from(paraEl.children)) {
    const ln = localName(child);
    if (ln === 'run') {
      // Runs may contain text, line breaks, images, and inline tables. Emit
      // inline pieces to the buffer; break out any tables as their own chunk.
      for (const gchild of Array.from(child.children)) {
        const gln = localName(gchild);
        if (gln === 't') {
          // 한글 writes a line break and a tab inside the <hp:t> they belong to.
          const text = mapPuaStringToUnicode(hwpxTextOf(gchild));
          if (text) {
            const charPrIdRef = attr(child, 'charPrIDRef', attr(child, 'charPrId', ''));
            const cs = charPrIdRef ? caches.charShapes.get(charPrIdRef) : undefined;
            text.split('\n').forEach((line, i) => {
              if (i) inlineBuf.push('<br/>');
              if (line) inlineBuf.push(renderTextRun(line, cs, caches));
            });
          }
        } else if (gln === 'lineBreak') {
          inlineBuf.push('<br/>');
        } else if (gln === 'tab') {
          inlineBuf.push('\t');
        } else if (gln === 'pic') {
          inlineBuf.push(renderPicture(gchild, caches));
        } else if (gln === 'tbl') {
          flushInline();
          chunks.push({ kind: 'table', el: gchild });
        } else if (gln === 'rect') {
          // Rectangle shapes may contain nested paragraphs (subList) — treat
          // as a table-like block for HTML output.
          const nestedTables = findDirectTables(gchild);
          for (const t of nestedTables) {
            flushInline();
            chunks.push({ kind: 'table', el: t });
          }
        }
        // ctrl/pageNum/secPr etc are skipped.
      }
    } else if (ln === 'lineBreak') {
      inlineBuf.push('<br/>');
    }
  }
  flushInline();

  // If the paragraph is entirely empty (no inline text and no tables), emit a
  // single empty <p> so vertical spacing still shows up.
  if (chunks.length === 0) {
    parts.push(`<p${emptyStyle}>&#8203;</p>`);
    return parts;
  }

  const bulletPrefix = bulletChar
    ? `<span class="hwp-bullet">${escapeHtml(bulletChar)}&nbsp;</span>`
    : '';
  let bulletUsed = false;

  for (const chunk of chunks) {
    if (chunk.kind === 'inline') {
      const blank = !chunk.html.trim();
      // 한글 shows the empty line a paragraph's last line break opens; a browser drops a <br> that ends its block.
      // A zero-width space after it keeps the line, and is no text on either side (MEASURE_SCRIPT, htmlText).
      const html = blank ? '&#8203;' : /<br\/>\s*$/.test(chunk.html) ? `${chunk.html}&#8203;` : chunk.html;
      const prefix = !bulletUsed ? bulletPrefix : '';
      bulletUsed = true;
      parts.push(`<p${blank && !prefix ? emptyStyle : textStyle}>${prefix}${html}</p>`);
    } else {
      // A treat-as-char table follows its paragraph's CENTER/RIGHT alignment.
      parts.push(renderTable(chunk.el, caches, paraShape?.alignment));
    }
  }

  return parts;
}

/** Emit CSS style for a paragraph based on paraShape. */
function paragraphStyle(paraShape: ParaShapeInfo | undefined): string {
  const decl: string[] = [];
  decl.push('margin:0');
  if (!paraShape) {
    return decl.length ? ` style="${decl.join(';')}"` : '';
  }
  const align = paraShape.alignment;
  if (align === 1) decl.push('text-align:left');
  else if (align === 2) decl.push('text-align:right');
  else if (align === 3) decl.push('text-align:center');
  else if (align === 4) decl.push('text-align:justify;text-align-last:justify');
  else if (align === 0) decl.push('text-align:justify');
  if (paraShape.leftMargin) decl.push(`margin-left:${hu2mm(paraShape.leftMargin).toFixed(2)}mm`);
  if (paraShape.rightMargin) decl.push(`margin-right:${hu2mm(paraShape.rightMargin).toFixed(2)}mm`);
  if (paraShape.indent > 0) decl.push(`text-indent:${hu2mm(paraShape.indent).toFixed(2)}mm`);
  else if (paraShape.indent < 0) {
    // Hanging indent: shift body lines right, pull first-line back.
    const hang = hu2mm(-paraShape.indent);
    decl.push(`padding-left:${hang.toFixed(2)}mm`);
    decl.push(`text-indent:-${hang.toFixed(2)}mm`);
  }
  // 한글 adds one paragraph's spacing below to the next one's spacing above; a browser collapses two margins into the
  // larger, losing the smaller wherever both are set. Padding never collapses, and a paragraph has no box of its
  // own to show (no border, no background), so the spacing is padding.
  if (paraShape.spacingBefore) decl.push(`padding-top:${hu2mm(paraShape.spacingBefore).toFixed(2)}mm`);
  if (paraShape.spacingAfter) decl.push(`padding-bottom:${hu2mm(paraShape.spacingAfter).toFixed(2)}mm`);
  // lineSpacing is a percent-like value; 160 = 160% = 1.6.
  if (paraShape.lineSpacing && paraShape.lineSpacing !== 160) {
    decl.push(`line-height:${(paraShape.lineSpacing / 100).toFixed(2)}`);
  }
  decl.push('white-space:pre-wrap');
  return ` style="${decl.join(';')}"`;
}

/** Return the bullet character (already PUA-mapped) or empty when none. */
function getBulletChar(paraShape: ParaShapeInfo | undefined, caches: Caches): string {
  if (!paraShape?.bulletId) return '';
  const raw = caches.bullets?.get(String(paraShape.bulletId));
  if (!raw) return '';
  return mapPuaStringToUnicode(raw).trim();
}

// ── Text run styling ──

function renderTextRun(text: string, cs: CharShapeInfo | undefined, caches: Caches): string {
  // Text runs may span multiple scripts (Hangul/Latin) which use different
  // fonts. Rather than split every run per-character, use the primary
  // (Hangul) font for the span — browsers with the Korean font installed
  // will substitute Latin glyphs from that font automatically, matching HWP.
  const decl: string[] = [];
  if (cs) {
    const fontSize = hu2mm(cs.height);
    decl.push(`font-size:${fontSize.toFixed(2)}mm`);
    if (cs.fontName) {
      const kind = caches.fontKinds.get(cs.fontName);
      decl.push(`font-family:${cssFontFamily(cs.fontName, kind)}`);
    }
    if (cs.textColor && cs.textColor !== '#000000') decl.push(`color:${cs.textColor}`);
    if (cs.bold) decl.push('font-weight:bold');
    if (cs.italic) decl.push('font-style:italic');
    const decorations: string[] = [];
    if (cs.underline) decorations.push('underline');
    if (cs.strikeout) decorations.push('line-through');
    if (decorations.length) {
      const shape = (cs.underlineShape || 'SOLID').toUpperCase();
      const styleMap: Record<string, string> = {
        DOUBLE: 'double', DOT: 'dotted', DASH: 'dashed', DASHED: 'dashed', WAVE: 'wavy',
      };
      const style = styleMap[shape] ?? 'solid';
      decl.push(`text-decoration:${decorations.join(' ')} ${style}`);
    }
    if (cs.spacing) {
      const spacingMm = (cs.spacing / 100) * hu2mm(cs.height);
      decl.push(`letter-spacing:${spacingMm.toFixed(2)}mm`);
    }
  }
  const styleAttr = decl.length ? ` style="${decl.join(';')}"` : '';
  return `<span${styleAttr}>${escapeHtml(text)}</span>`;
}

function cssFontFamily(name: string, kind: ReturnType<Caches['fontKinds']['get']>): string {
  const chain = fontFamilyWithFallback(name, kind);
  // fontFamilyWithFallback returns a comma-separated list. Emit CSS with
  // single-quoted font names (the outer HTML attribute uses double quotes,
  // so we can't reuse " here without escaping every occurrence).
  return chain
    .split(',')
    .map(s => s.trim().replace(/^"|"$/g, ''))
    .map(s => {
      if (/^(serif|sans-serif|monospace|cursive|fantasy)$/.test(s)) return s;
      if (/[\s'"]/.test(s) || /[^\x20-\x7e]/.test(s)) return `'${s.replace(/'/g, "\\'")}'`;
      return s;
    })
    .join(', ');
}

// ── Images ──

function renderPicture(picEl: Element, caches: Caches): string {
  const w = hu2mm(intAttr(picEl, 'width', 0));
  const h = hu2mm(intAttr(picEl, 'height', 0));
  // In HWPX native format the image ref is on <hc:img binaryItemIDRef="...">,
  // not on <hp:pic> directly. Handle both.
  let ref = attr(picEl, 'binaryItemIDRef', '');
  if (!ref) {
    const imgEl = find(picEl, 'img');
    if (imgEl) ref = attr(imgEl, 'binaryItemIDRef', '');
  }
  if (!ref) return '';

  const href = binDataHref(caches.binData, ref);
  if (!href) {
    // The package carries no picture under that id; emit an empty placeholder so the text still flows.
    if (w > 0 && h > 0) {
      return `<span class="hwp-img-missing" style="display:inline-block;width:${w.toFixed(2)}mm;height:${h.toFixed(2)}mm;"></span>`;
    }
    return '';
  }
  const size = w > 0 && h > 0
    ? ` style="width:${w.toFixed(2)}mm;height:${h.toFixed(2)}mm;vertical-align:middle;"`
    : '';
  return `<img src="${escapeHtml(href)}" alt=""${size}/>`;
}

// ── Table rendering ──

function renderTable(tblEl: Element, caches: Caches, paraAlign?: number): string {
  const rows = children(tblEl, 'tr');
  if (rows.length === 0) return '';

  const tableBorderFillId = attr(tblEl, 'borderFillIDRef', '');
  const tableBf = tableBorderFillId ? caches.borderFills.get(tableBorderFillId) : undefined;

  // Column widths (in HWPUNIT) — we output percentage or mm per column so the
  // table lays out at its declared size.
  const colWidths = buildColWidths(rows);
  const cols = [...colWidths.keys()].sort((a, b) => a - b);

  const tableDecl: string[] = [];
  tableDecl.push('border-collapse:collapse');
  // Anchored/inline table with an explicit width from <hp:sz>.
  const szEl = find(tblEl, 'sz');
  const declaredWidth = szEl ? hu2mm(intAttr(szEl, 'width', 0)) : 0;
  if (declaredWidth > 0) tableDecl.push(`width:${declaredWidth.toFixed(2)}mm`);
  tableDecl.push('table-layout:fixed');
  if (paraAlign === 3) tableDecl.push('margin-left:auto;margin-right:auto');
  else if (paraAlign === 2) tableDecl.push('margin-left:auto;margin-right:0');

  // 쪽 경계에서 나눔 (hp:tbl pageBreak): CELL = 나눔 (rows split, cell text too), TABLE = 셀 단위로 나눔
  // (rows stay whole), NONE = 나누지 않음 (the table stays on one page). Print and paged previews honour it
  // through break-inside; data-page-break keeps the setting visible to later tools.
  const pageBreak = attr(tblEl, 'pageBreak', 'CELL').toUpperCase();
  if (pageBreak === 'NONE') tableDecl.push('break-inside:avoid;page-break-inside:avoid');
  const rowStyle = pageBreak === 'TABLE' ? ' style="break-inside:avoid;page-break-inside:avoid"' : '';

  // 캡션 (hp:caption): TOP/BOTTOM become the table's <caption> on that side; LEFT/RIGHT, which a table caption
  // cannot express, put the caption beside the table in a flex row. The caption keeps the form's side either way.
  const caption = tableCaption(tblEl, caches);
  const sideCaption = caption && (caption.side === 'left' || caption.side === 'right') ? caption : null;
  if (sideCaption) {
    // The row carries the paragraph alignment, not the table inside it.
    const i = tableDecl.findIndex((d) => d.startsWith('margin-left'));
    if (i >= 0) tableDecl.splice(i, 1);
  }

  const parts: string[] = [`<table data-page-break="${escapeHtml(pageBreak.toLowerCase())}" style="${tableDecl.join(';')}">`];
  if (caption && !sideCaption) {
    const pad = caption.side === 'top' ? `0 0 ${caption.gapMm.toFixed(2)}mm 0` : `${caption.gapMm.toFixed(2)}mm 0 0 0`;
    parts.push(`<caption data-hwp-caption="${caption.side}" style="caption-side:${caption.side};padding:${pad};text-align:left">${caption.html}</caption>`);
  }

  // Emit <colgroup> so column widths line up even before any cell text pushes
  // things around. Uses the per-column widths derived above.
  if (cols.length > 0) {
    parts.push('<colgroup>');
    for (const c of cols) {
      const wHu = colWidths.get(c) ?? 0;
      const wMm = hu2mm(wHu);
      parts.push(`<col style="width:${wMm.toFixed(2)}mm"/>`);
    }
    parts.push('</colgroup>');
  }

  // 제목 줄 자동 반복 (repeatHeader="1"): the leading rows made of header cells (hp:tc header="1") go in
  // <thead>, which print repeats on every page the table spans.
  let headerRows = 0;
  if (attr(tblEl, 'repeatHeader', '0') === '1') {
    while (headerRows < rows.length - 1) {
      const cells = findDirectCells(rows[headerRows]);
      if (!cells.length || !cells.every((c) => attr(c, 'header', '0') === '1')) break;
      headerRows++;
    }
  }
  rows.forEach((rowEl, i) => {
    if (headerRows && i === 0) parts.push('<thead>');
    if (i === headerRows) parts.push('<tbody>');
    parts.push(`<tr${rowStyle}>`);
    for (const cellEl of findDirectCells(rowEl)) {
      const cellHtml = renderCell(cellEl, caches, tableBf);
      if (cellHtml) parts.push(cellHtml);
    }
    parts.push('</tr>');
    if (headerRows && i === headerRows - 1) parts.push('</thead>');
  });
  parts.push('</tbody></table>');
  if (!sideCaption) return parts.join('');

  const table = parts.join('');
  const justify = paraAlign === 3 ? 'center' : paraAlign === 2 ? 'flex-end' : 'flex-start';
  const capDecl = [sideCaption.widthMm > 0 ? `flex:0 0 ${sideCaption.widthMm.toFixed(2)}mm` : 'flex:0 1 auto', `align-self:${sideCaption.align}`];
  const capHtml = `<div class="hwp-caption" style="${capDecl.join(';')}">${sideCaption.html}</div>`;
  const tableBox = `<div style="flex:0 0 auto">${table}</div>`;
  return `<div class="hwp-captioned" data-hwp-caption="${sideCaption.side}" style="display:flex;align-items:flex-start;justify-content:${justify};column-gap:${sideCaption.gapMm.toFixed(2)}mm">` +
    (sideCaption.side === 'left' ? capHtml + tableBox : tableBox + capHtml) + `</div>`;
}

interface TableCaption {
  side: 'top' | 'bottom' | 'left' | 'right';
  html: string;
  /** Space between the caption and the table (hp:caption gap). */
  gapMm: number;
  /** Width of a LEFT/RIGHT caption (hp:caption width); 0 when unset. */
  widthMm: number;
  /** Cross-axis alignment of a LEFT/RIGHT caption, from its subList vertAlign. */
  align: 'flex-start' | 'center' | 'flex-end';
}

/** The table's own caption (a direct hp:caption child), or null. HWP's default side is BOTTOM. */
function tableCaption(tblEl: Element, caches: Caches): TableCaption | null {
  const capEl = findChild(tblEl, 'caption');
  if (!capEl) return null;
  const subList = findChild(capEl, 'subList') ?? capEl;
  const html = renderContainerChildren(subList, caches).filter(Boolean).join('');
  if (!html) return null;
  const raw = attr(capEl, 'side', 'BOTTOM').toUpperCase();
  const side = raw === 'TOP' ? 'top' : raw === 'LEFT' ? 'left' : raw === 'RIGHT' ? 'right' : 'bottom';
  const va = attr(subList, 'vertAlign', 'TOP').toUpperCase();
  return {
    side,
    html,
    gapMm: hu2mm(Math.max(0, intAttr(capEl, 'gap', 0))),
    widthMm: hu2mm(Math.max(0, intAttr(capEl, 'width', 0))),
    align: va === 'CENTER' ? 'center' : va === 'BOTTOM' ? 'flex-end' : 'flex-start',
  };
}

/** Build a colAddr → widthHu map by scanning all rows, exactly like the SVG renderer. */
function buildColWidths(rows: Element[]): Map<number, number> {
  const colWidths = new Map<number, number>();
  for (const rowEl of rows) {
    for (const cellEl of findDirectCells(rowEl)) {
      const addrEl = findChild(cellEl, 'cellAddr');
      const colAddr = addrEl ? intAttr(addrEl, 'colAddr', 0) : intAttr(cellEl, 'colAddr', 0);
      const spanEl = findChild(cellEl, 'cellSpan');
      const colSpan = spanEl ? intAttr(spanEl, 'colSpan', 1) : intAttr(cellEl, 'colSpan', 1);
      const szEl = findChild(cellEl, 'cellSz');
      const wHu = szEl ? intAttr(szEl, 'width', 0) : intAttr(cellEl, 'width', 0);
      if (colSpan === 1 && wHu > 0) colWidths.set(colAddr, wHu);
    }
  }
  // Derive unknown columns from merged cells iteratively.
  let progress = true;
  while (progress) {
    progress = false;
    for (const rowEl of rows) {
      for (const cellEl of findDirectCells(rowEl)) {
        const addrEl = findChild(cellEl, 'cellAddr');
        const colAddr = addrEl ? intAttr(addrEl, 'colAddr', 0) : intAttr(cellEl, 'colAddr', 0);
        const spanEl = findChild(cellEl, 'cellSpan');
        const colSpan = spanEl ? intAttr(spanEl, 'colSpan', 1) : intAttr(cellEl, 'colSpan', 1);
        if (colSpan <= 1) continue;
        const szEl = findChild(cellEl, 'cellSz');
        const totalW = szEl ? intAttr(szEl, 'width', 0) : intAttr(cellEl, 'width', 0);
        if (totalW <= 0) continue;
        let known = 0, unknown = -1, unknownCount = 0;
        for (let c = colAddr; c < colAddr + colSpan; c++) {
          if (colWidths.has(c)) known += colWidths.get(c)!;
          else { unknown = c; unknownCount++; }
        }
        if (unknownCount === 1 && unknown >= 0) {
          const derived = totalW - known;
          if (derived > 0 && !colWidths.has(unknown)) {
            colWidths.set(unknown, derived);
            progress = true;
          }
        }
      }
    }
  }
  return colWidths;
}

function renderCell(cellEl: Element, caches: Caches, tableBf: BorderFillInfo | undefined): string {
  const addrEl = findChild(cellEl, 'cellAddr');
  void addrEl;
  const spanEl = findChild(cellEl, 'cellSpan');
  const colSpan = spanEl ? intAttr(spanEl, 'colSpan', 1) : intAttr(cellEl, 'colSpan', 1);
  const rowSpan = spanEl ? intAttr(spanEl, 'rowSpan', 1) : intAttr(cellEl, 'rowSpan', 1);
  const szEl = findChild(cellEl, 'cellSz');
  const cellHeightHu = szEl ? intAttr(szEl, 'height', 0) : intAttr(cellEl, 'height', 0);

  const borderFillId = attr(cellEl, 'borderFillIDRef', '');
  const bf = borderFillId ? caches.borderFills.get(borderFillId) : tableBf;

  const subList = find(cellEl, 'subList');
  const vertAlign = subList ? attr(subList, 'vertAlign', 'TOP').toUpperCase() : 'TOP';

  // As 한글 applies them: the cell's own margins only with hasMargin="1", else the table's (svg-utils.ts).
  const readMargin = (side: 'left' | 'right' | 'top' | 'bottom'): number => cellMarginHu(cellEl, side);
  const mLeft = hu2mm(readMargin('left'));
  const mRight = hu2mm(readMargin('right'));
  const mTop = hu2mm(readMargin('top'));
  const mBottom = hu2mm(readMargin('bottom'));

  const decl: string[] = [];
  decl.push(`padding:${mTop.toFixed(2)}mm ${mRight.toFixed(2)}mm ${mBottom.toFixed(2)}mm ${mLeft.toFixed(2)}mm`);
  if (cellHeightHu > 0) decl.push(`height:${hu2mm(cellHeightHu).toFixed(2)}mm`);
  const va = vertAlign === 'CENTER' ? 'middle' : vertAlign === 'BOTTOM' ? 'bottom' : 'top';
  decl.push(`vertical-align:${va}`);
  const borders = cellBorderStyles(bf);
  decl.push(...borders);
  const fill = cellFillStyle(bf, caches, szEl ? hu2mm(intAttr(szEl, 'width', 0)) : 1, hu2mm(cellHeightHu));
  if (fill) decl.push(fill);

  const attrs: string[] = [];
  if (colSpan > 1) attrs.push(`colspan="${colSpan}"`);
  if (rowSpan > 1) attrs.push(`rowspan="${rowSpan}"`);
  attrs.push(`style="${decl.join(';')}"`);

  // Cell content: paragraphs (and possibly nested tables) live under <subList>.
  const cellChildren = subList ?? cellEl;
  const contentParts = renderContainerChildren(cellChildren, caches);
  const content = contentParts.filter(Boolean).join('');
  return `<td ${attrs.join(' ')}>${content}</td>`;
}

function cellBorderStyles(bf: BorderFillInfo | undefined): string[] {
  if (!bf) return [];
  const sides: Array<'left' | 'right' | 'top' | 'bottom'> = ['top', 'right', 'bottom', 'left'];
  const decl: string[] = [];
  for (const side of sides) {
    const type = bf[`${side}BorderType` as keyof BorderFillInfo] as string;
    const width = bf[`${side}BorderWidth` as keyof BorderFillInfo] as string;
    const color = bf[`${side}BorderColor` as keyof BorderFillInfo] as string;
    if (!type || type === 'NONE' || type === 'none') {
      decl.push(`border-${side}:none`);
      continue;
    }
    const cssStyle = mapBorderStyle(type);
    const w = normalizeWidth(width);
    decl.push(`border-${side}:${w} ${cssStyle} ${color}`);
  }
  return decl;
}

function mapBorderStyle(type: string): string {
  const t = type.toUpperCase();
  switch (t) {
    case 'DASHED':
    case 'DASH': return 'dashed';
    case 'DOT': return 'dotted';
    // 한글's two- and three-line borders (thin-thin, thin-thick, thick-thin, thin-thick-thin): CSS has one double.
    case 'DOUBLE':
    case 'DOUBLE_SLIM':
    case 'SLIM_THICK':
    case 'THICK_SLIM':
    case 'SLIM_THICK_SLIM': return 'double';
    case 'LONG_DASH': return 'dashed';
    case 'CIRCLE': return 'dotted';
    case 'DASH_DOT':
    case 'DASH_DOT_DOT': return 'dashed';
    default: return 'solid';
  }
}

function normalizeWidth(w: string): string {
  // Sample values: "0.12 mm", "0.5mm". Preserve as-is once whitespace is
  // squeezed out.
  const s = (w || '0.1mm').replace(/\s+/g, '');
  return s;
}

function cellFillStyle(bf: BorderFillInfo | undefined, caches: Caches, wMm = 1, hMm = 1): string {
  if (!bf) return '';
  // Gradation first: when a fillBrush carries both, HWP paints the gradient.
  if (bf.gradientColors && bf.gradientColors.length > 0) return cssGradation(gradationOf(bf), wMm, hMm);
  if (bf.fillColor) return `background-color:${bf.fillColor}`;
  if (bf.imageBinDataId) {
    const href = binDataHref(caches.binData, binDataItemId(bf.imageBinDataId));
    if (href) {
      const size = (bf.imageFillMode ?? 'RESIZE') === 'RESIZE' ? 'cover' : 'contain';
      return `background:url(${href}) center/${size} no-repeat`;
    }
  }
  return '';
}

// ── Utility ──

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function defaultCss(page: PageCss, className: string): string {
  const w = escapeHtml(className);
  const pageW = page.pageWmm.toFixed(2);
  const pageH = page.pageHmm.toFixed(2);
  const padT = page.padTopMm.toFixed(2);
  const padR = page.padRightMm.toFixed(2);
  const padB = page.padBottomMm.toFixed(2);
  const padL = page.padLeftMm.toFixed(2);
  return `
@page { size: ${pageW}mm ${pageH}mm; margin: ${padT}mm ${padR}mm ${padB}mm ${padL}mm; }
body { margin: 0; background: #d9d9d9; font-family: '함초롬돋움', 'HCR Dotum', '맑은 고딕', 'Malgun Gothic', 'Apple SD Gothic Neo', sans-serif; }
.${w} { width: ${pageW}mm; margin: 8mm auto; padding: ${padT}mm ${padR}mm ${padB}mm ${padL}mm; background: #fff; box-shadow: 0 2px 10px rgba(0,0,0,0.15); box-sizing: border-box; color: #000; overflow-wrap: break-word; }
.${w} p { margin: 0; padding: 0; line-height: 1.6; word-break: keep-all; }
.${w} table { margin: 2mm 0; max-width: 100%; }
.${w} td { vertical-align: top; box-sizing: border-box; }
.${w} img { max-width: 100%; height: auto; }
.${w} .hwp-bullet { display: inline-block; }
.${w} .hwp-pagebreak { display: block; height: 0; margin: 12mm -${padL}mm; border-top: 1px dashed #bbb; }
@media print {
  body { background: #fff; }
  .${w} { width: auto; margin: 0; padding: 0; box-shadow: none; }
  .${w} .hwp-pagebreak { border: none; margin: 0; }
}
`;
}

// Silence unused-import warning for CharShapeInfo when TypeScript can't infer
// its use through the exported HtmlOptions type.
void isCJK;
