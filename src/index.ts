import { convertHwpToHwpx } from './hwp/converter.js';
import { extractHwpxZip, loadHwpxDom, type HwpxDom } from './hwpx/loader.js';
import { renderToSvg, renderPageToSvg, registerFont, clearFonts } from './renderer/svg-renderer.js';
import { renderToHtml, type HtmlOptions } from './renderer/html-renderer.js';
export { registerFont, clearFonts } from './renderer/svg-renderer.js';
export { renderToHtml, type HtmlOptions } from './renderer/html-renderer.js';
import * as fs from './fs/idb-fs.js';
import { packageHwpx, hwpxEntries, hwpxPackageFaults, unregisteredBinData } from './hwpx/package.js';
import { allTables, attachMeasurement, carry, cellFillsOf, nextObjectId, compareBlocks, flatParagraphs, htmlBlocks, htmlRoot, owpmlBlocks, RENDERED_BREAKS, type Carry, type HwpxApplied, type HwpxGap } from './hwpx/html-apply.js';
import { ShapeBook, carryFormatting } from './hwpx/format-apply.js';
import { releaseTable, tablesPastThePage } from './hwpx/table-flow.js';
import { getPageDims } from './renderer/svg-cache.js';
import { dropAllLineLayout, pageContentHeight, writeLineLayout, HWPUNIT_PER_PX, type HwpxBlockLines, type HwpxMeasurement } from './hwpx/line-layout.js';
import { addPicture, decodeDataUri, insertPicture, nextBinDataId } from './hwpx/pictures.js';

export type { HwpxDom } from './hwpx/loader.js';
export { HWPX_MIMETYPE, hwpxEntries, hwpxPackageFaults, unregisteredBinData } from './hwpx/package.js';
export { MEASURE_SCRIPT, HWPUNIT_PER_PX } from './hwpx/line-layout.js';
export type { HwpxLine, HwpxBlockLines, HwpxMeasurement } from './hwpx/line-layout.js';
export type { HwpxGap, HwpxApplied, HtmlPicture } from './hwpx/html-apply.js';
export { cssLengthToHwpUnit } from './hwpx/html-apply.js';
export { checkHtml, checkHtmlElement, normalizeHtml, withHangulLineBoxes, withHangulCellBorders } from './hwpx/html-rules.js';
export type { HtmlViolation } from './hwpx/html-rules.js';

/** How a written document carries its paragraphs' line layout. */
export type LineLayoutMode =
  /** Write the measured layout, and none where there is no measurement. The default. */
  | 'measured'
  /** Write none at all and let the reader lay every paragraph out. The fallback if 한글 disagrees with ours. */
  | 'none';

/**
 * The single place the line layout is turned on and off.
 *
 * Writing a measured layout is what makes an edited paragraph wrap where it was shown wrapping, and it is the
 * default. It is also the riskier of the two: another project measured synthetic line positions moving a
 * document from 10 pages to 17, and a reader that disagrees with the positions can paginate differently. If
 * 한글 ever disagrees with ours, set this to 'none' — every paragraph is then laid out by 한글 itself, which is
 * the remedy the format's own tooling prescribes for a paragraph whose text changed.
 */
export const DEFAULT_LINE_LAYOUT: LineLayoutMode = 'measured';

export interface ApplyHtmlOptions {
  /**
   * The line layout of the edited HTML, measured by the host with MEASURE_SCRIPT in a browser. Without it no
   * layout is written and the reader lays the document out.
   */
  measurement?: HwpxMeasurement;
  /** Overrides DEFAULT_LINE_LAYOUT for this document. */
  lineLayout?: LineLayoutMode;
}

export interface ApplyHtmlResult {
  /** The .hwpx bytes. */
  bytes: Uint8Array;
  /** Everything the OWPML could not take. Empty means the edit went across whole. */
  gaps: HwpxGap[];
  applied: HwpxApplied & { relaid: number };
}

let docCounter = 0;
function generateDocId(): string {
  return `doc_${Date.now()}_${docCounter++}`;
}

function detectFormat(data: ArrayBuffer): 'hwp' | 'hwpx' {
  const bytes = new Uint8Array(data, 0, 8);
  if (bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0) return 'hwp';
  if (bytes[0] === 0x50 && bytes[1] === 0x4B) return 'hwpx';
  throw new Error('Unknown file format: not HWP or HWPX');
}

export class HwpxDocument {
  private dom: HwpxDom;
  private cachedPages: string[] | null = null;

  private constructor(dom: HwpxDom) {
    this.dom = dom;
  }

  static async fromHwp(data: ArrayBuffer, docId?: string): Promise<HwpxDocument> {
    const id = docId ?? generateDocId();
    await convertHwpToHwpx(data, id);
    const dom = await loadHwpxDom(id);
    return new HwpxDocument(dom);
  }

  static async fromHwpx(data: ArrayBuffer, docId?: string): Promise<HwpxDocument> {
    const id = docId ?? generateDocId();
    await extractHwpxZip(data, id);
    const dom = await loadHwpxDom(id);
    return new HwpxDocument(dom);
  }

  static async open(data: ArrayBuffer, docId?: string): Promise<HwpxDocument> {
    const format = detectFormat(data);
    if (format === 'hwp') return HwpxDocument.fromHwp(data, docId);
    return HwpxDocument.fromHwpx(data, docId);
  }

  static async fromFs(docId: string): Promise<HwpxDocument> {
    const dom = await loadHwpxDom(docId);
    return new HwpxDocument(dom);
  }

  renderPage(pageIndex: number): string | null {
    return renderPageToSvg(this.dom, pageIndex);
  }

  renderAllPages(): string[] {
    if (!this.cachedPages) {
      this.cachedPages = renderToSvg(this.dom);
    }
    return this.cachedPages;
  }

  renderHtml(options?: HtmlOptions): string {
    return renderToHtml(this.dom, options);
  }

  get pageCount(): number {
    return this.renderAllPages().length;
  }

  get docId(): string {
    return this.dom.docId;
  }

  getHeaderDom(): Document {
    return this.dom.header;
  }

  getSectionDom(index: number): Document {
    return this.dom.sections[index];
  }

  get sectionCount(): number {
    return this.dom.sectionCount;
  }

  invalidateCache(): void {
    this.cachedPages = null;
  }

  async save(): Promise<void> {
    const serializer = new XMLSerializer();
    await fs.writeFile(this.dom.docId, 'Contents/header.xml',
      serializer.serializeToString(this.dom.header));
    for (let i = 0; i < this.dom.sections.length; i++) {
      await fs.writeFile(this.dom.docId, `Contents/section${i}.xml`,
        serializer.serializeToString(this.dom.sections[i]));
    }
    this.invalidateCache();
  }

  /** The document as it stands, packaged as .hwpx bytes (mimetype first and stored). */
  async toBytes(extra: Record<string, Uint8Array | string> = {}): Promise<Uint8Array> {
    await this.save();
    return packageHwpx(this.dom.docId, extra);
  }

  /**
   * This document with the edits in `html` carried back into it, as .hwpx bytes.
   *
   * `html` is what renderHtml produced for this document, edited. The edit is carried back by structure
   * (hwpx/html-apply.ts): tables, rows and cells anchor the alignment, and inside a cell paragraphs are matched
   * by text, so a paragraph may be changed, split, joined or deleted. Line layout comes from
   * `options.measurement` — a host runs MEASURE_SCRIPT over the same HTML in a browser — because the wrap
   * cannot be worked out without the real font metrics.
   *
   * Everything the OWPML cannot take is in the result's `gaps`, never dropped in silence. The document is
   * reopened from the bytes before they are returned and checked against the edit; if that disagrees, nothing
   * is returned at all and the call throws, because a document that quietly lost half its text is worse than
   * no document.
   */
  async applyHtml(html: string, options: ApplyHtmlOptions = {}): Promise<ApplyHtmlResult> {
    const sections = this.dom.sections;
    const roots = sections.map((s) => s.documentElement!).filter(Boolean);
    const before = roots.flatMap(owpmlBlocks);
    // The blocks read off the OWPML must be the blocks this library's own renderer emits, or the alignment is
    // reading a different document than the one the edit was made on.
    const drift = compareBlocks(before, htmlBlocks(htmlRoot(this.renderHtml({ full: false }))));
    if (drift) throw new Error(`Cannot apply HTML to this document: reading its OWPML disagrees with rendering it (${drift}).`);

    const out: Carry = {
      gaps: [],
      applied: { changed: 0, added: 0, removed: 0, tablesRemoved: 0, tablesAdded: 0, cellsResized: 0, pageBreaks: 0, tablesReleased: 0, rowsAdded: 0, rowsRemoved: 0, pictures: 0, formatted: 0 },
      pictures: [],
      paragraphs: [],
      models: allTables(before),
      objectIds: { next: nextObjectId(roots) },
      flowTables: []
    };
    // HTML rendered before the renderer read 한글's in-text line breaks keeps them as they are (html-apply.ts).
    out.legacyBreaks = !html.includes(RENDERED_BREAKS);
    out.cellFills = cellFillsOf(this.dom.header);
    const root = htmlRoot(html);
    const edited = htmlBlocks(root);
    attachMeasurement(edited, root, options.measurement);
    carry(before, edited, 'document', out, 'section');
    await this.addPictures(out);
    this.carryFormatting(out);
    this.releaseTables(out, edited);
    const relaid = this.relayout(html, options, out);
    this.invalidateCache();

    // META-INF/container.xml declares a text preview as a root file, and the converter writes none, so the
    // package would name a part it does not hold. The document's own text stands in for it.
    const bytes = await this.toBytes({ 'Preview/PrvText.txt': this.plainText().slice(0, 4000) });
    await this.verify(bytes, out);
    return { bytes, gaps: out.gaps, applied: { ...out.applied, relaid } };
  }

  /**
   * Write in the pictures the edit added: the bytes into BinData, an item into the manifest naming that file,
   * and an <hp:pic> in the paragraph referring to it by that item's id. A picture whose bytes cannot be read is
   * reported rather than written as something a reader would refuse.
   */
  private async addPictures(out: Carry): Promise<void> {
    if (!out.pictures.length) return;
    let nextId = await nextBinDataId(this.dom.docId);
    for (const { para, where, picture } of out.pictures) {
      const decoded = decodeDataUri(picture.src);
      if (!decoded) {
        out.gaps.push({ kind: 'image', where, detail: 'an image could not be read as a picture this format carries, so it is not in the .hwpx' });
        continue;
      }
      const binDataId = nextId++;
      await addPicture(this.dom.docId, { ...decoded, width: picture.width, height: picture.height }, binDataId);
      insertPicture(para, binDataId, { ...decoded, width: picture.width, height: picture.height });
      out.applied.pictures++;
    }
    // The pictures are now files in the document, so the loaded picture map is out of date.
    this.dom.binData = (await loadHwpxDom(this.dom.docId)).binData;
  }

  /**
   * Write the formatting the browser showed into the paragraphs that hold the edit: each run's character shape
   * and each paragraph's shape, where they differ from what the original's shapes say. Without a measurement
   * there is no computed style to go by and the original's formatting stands.
   */
  private carryFormatting(out: Carry): void {
    const pairs = out.paragraphs.flatMap(({ para, chunk, chunks, block }) => (block.style ? [{ para, chunk, chunks, style: block.style }] : []));
    if (!pairs.length) return;
    const book = new ShapeBook(this.dom.header);
    const restyled = carryFormatting(book, pairs);
    out.applied.formatted = restyled.formatted;
  }

  /**
   * Release from its line every treat-as-char table the edit made too long for the page it starts on, so 한글
   * breaks it across pages where the HTML does instead of moving it whole to the next page (hwpx/table-flow.ts).
   * Where it starts is only known from a measurement; without one every table stays as the form had it.
   */
  private releaseTables(out: Carry, edited: ReturnType<typeof htmlBlocks>): void {
    const section = this.dom.sections[0]?.documentElement;
    if (!section || !out.flowTables?.length) return;
    const dims = getPageDims(section);
    const pageHeight = ((dims.pageBottom - dims.contentTop) * 96) / 25.4;
    const past = tablesPastThePage(edited, pageHeight);
    if (!past.size) return;
    const book = new ShapeBook(this.dom.header);
    const alignName = ['JUSTIFY', 'LEFT', 'RIGHT', 'CENTER', 'DISTRIBUTE'];
    for (const { tbl, para, block } of out.flowTables) {
      if (!past.has(block)) continue;
      const align = alignName[book.paraState(para.getAttribute('paraPrIDRef') ?? '')?.align ?? 0] ?? 'JUSTIFY';
      const done = releaseTable(tbl, para, align);
      if (done === 'released') out.applied.tablesReleased++;
      else if (done === 'shares-paragraph')
        out.gaps.push({
          kind: 'layout',
          where: 'document',
          detail: `a table of ${block.rows.length} row(s) is too long for the page it starts on but shares its line with text, so it stays laid out as a character and 한글 moves it whole to the next page`
        });
    }
  }

  /** The document's text, paragraph by paragraph: what a reader shows as the package's text preview. */
  private plainText(): string {
    const roots = this.dom.sections.map((s) => s.documentElement!).filter(Boolean);
    return flatParagraphs(roots.flatMap(owpmlBlocks))
      .map((b) => b.text)
      .join('\n');
  }

  /** Replace every paragraph's line layout with the measured one. Returns how many paragraphs took one. */
  private relayout(html: string, options: ApplyHtmlOptions, out: Carry): number {
    void html;
    // Cleared first, always: whatever cannot be measured must end with no layout rather than the old one.
    dropAllLineLayout(this.dom.sections);
    const mode = options.lineLayout ?? DEFAULT_LINE_LAYOUT;
    if (mode === 'none') return 0;
    const measurement = options.measurement;
    if (!measurement) {
      out.gaps.push({ kind: 'layout', where: 'document', detail: 'the lines were not measured, so the reader lays the document out itself' });
      return 0;
    }
    // A line's position is counted from the top of its own page and the measurement is one continuous flow, so
    // the positions only hold while the document is one page long. Writing one that grows past the paper hands
    // the reader a layout disagreeing with its own pagination, which can move where it breaks pages.
    const paper = this.dom.sections.length ? pageContentHeight(this.dom.sections[0]) : 0;
    if (paper > 0 && measurement.contentHeight * HWPUNIT_PER_PX > paper * 1.02) {
      out.gaps.push({
        kind: 'layout',
        where: 'document',
        detail: 'the document is longer than one page and the lines were measured as one flow, so no line positions were written; the reader lays it out itself'
      });
      return 0;
    }
    const paragraphs = flatParagraphs(this.dom.sections.map((s) => s.documentElement!).filter(Boolean).flatMap(owpmlBlocks));
    const key = (text: string) => text.replace(/\s+/g, ' ').trim();
    const blocks: HwpxBlockLines[] = measurement.blocks;
    let at = 0;
    let relaid = 0;
    for (const block of paragraphs) {
      if (block.chunkCount > 1) continue;
      // Both walks are in document order, so a block that is not one of the next few is not there at all.
      const found = blocks.findIndex((m, i) => i >= at && i < at + 8 && key(m.text) === key(block.text));
      if (found < 0) continue;
      at = found + 1;
      writeLineLayout(block.para, blocks[found]);
      relaid++;
    }
    if (relaid < paragraphs.length)
      out.gaps.push({
        kind: 'layout',
        where: 'document',
        detail: `${paragraphs.length - relaid} paragraph(s) took no measured line layout; the reader lays those out itself`
      });
    return relaid;
  }

  /**
   * Reopen the written bytes and check the document that comes back is the document that was built.
   *
   * This is the packaging check, not the edit's: it catches a part that went missing, XML that did not survive
   * being serialised, and a package a reader would refuse. What the edit itself could not carry is a different
   * matter and is reported in `gaps`, so a deliberate difference from the edited HTML does not fail here while
   * a silent loss between building the document and writing it does. Either fault throws, and the bytes are
   * not returned at all: a caller should never be handed a document it would have to inspect itself.
   */
  private async verify(bytes: Uint8Array, out: Carry): Promise<void> {
    const intended = this.dom.sections.map((s) => s.documentElement!).filter(Boolean).flatMap(owpmlBlocks);
    const entries = await hwpxEntries(bytes);
    const reopened = await HwpxDocument.fromHwpx(bytes.slice().buffer as ArrayBuffer, `${this.dom.docId}-verify`);
    try {
      const contentHpf = await fs.readFileAsString(reopened.docId, 'Contents/content.hpf').catch(() => '');
      const faults = hwpxPackageFaults(entries, contentHpf);
      if (faults.length) throw new Error(`The .hwpx this edit produced is not a package a reader accepts: ${faults.join('; ')}.`);
      // A picture carried but not registered opens as no picture at all; the document still opens, so this is
      // reported rather than refused.
      const loose = unregisteredBinData(entries, contentHpf);
      if (loose.length)
        out.gaps.push({
          kind: 'image',
          where: 'document',
          detail: `${loose.length} picture(s) of the original are carried as files but named in no Contents/content.hpf item, so a reader may open the document without them`
        });
      const back = reopened.dom.sections.map((s) => s.documentElement!).filter(Boolean).flatMap(owpmlBlocks);
      const drift = compareBlocks(back, intended);
      if (drift) throw new Error(`The .hwpx this edit produced does not read back as the document that was written (${drift}).`);
    } finally {
      await reopened.close().catch(() => undefined);
    }
  }

  async close(): Promise<void> {
    await fs.deleteAll(this.dom.docId);
  }
}
