import { attr, intAttr, find, findAll, children, localName } from '../renderer/svg-utils.js';
import { owpmlParagraph, type OwpParaBlock } from './html-apply.js';
import { HP_NS, HWPUNIT_PER_PX, type HwpxLook, type HwpxParaLook, type HwpxRunLook } from './line-layout.js';

// Carrying the edited HTML's formatting into the OWPML.
//
// The text of an edit goes into the original's paragraphs, which keeps the form's own formatting where nothing
// else is said. But an edit is also formatting: a rewritten paragraph in a different size, a value made bold, a
// line given more room. What the owner saw is the browser's computed style of the edited HTML, so that is what is
// carried: MEASURE_SCRIPT records it run by run, and each run is written with a character shape (hh:charPr) that
// says the same, each paragraph with a paragraph shape (hh:paraPr) that says the same.
//
// The comparison is against what the shape already says, read the way the HTML renderer reads it, so a paragraph
// the edit left alone comes out with the very shapes it had. A shape that has to change is a copy of the one it
// replaces with only the differing properties rewritten — the copy keeps everything HTML cannot express (ratio,
// relative size, shadow, tab settings, keep-with-next) — and the same change made twice reuses one copy.

const HH_NS = 'http://www.hancom.co.kr/hwpml/2011/head';
const HC_NS = 'http://www.hancom.co.kr/hwpml/2011/core';
const LANGS = ['hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'];
const FONTFACE_LANGS = ['HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER', 'SYMBOL', 'USER'];
/** CSS generic families say nothing about which font, so they never replace the one the shape names. */
const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui', 'ui-serif', 'ui-sans-serif', 'ui-monospace', 'math', 'emoji', 'fangsong', 'inherit', 'initial']);
/** HWP's limits on letter spacing, in percent of the character size. */
const SPACING_MIN = -50;
const SPACING_MAX = 50;
/** The order OWPML's hh:charPr keeps its children in. */
const CHAR_CHILD_ORDER = ['fontRef', 'ratio', 'spacing', 'relSz', 'offset', 'italic', 'bold', 'underline', 'strikeout', 'outline', 'shadow', 'emboss', 'engrave', 'supscript', 'subscript'];
const ALIGN_BY_NUMBER = ['JUSTIFY', 'LEFT', 'RIGHT', 'CENTER', 'DISTRIBUTE'];
const ALIGN_NUMBER: Record<string, number> = { JUSTIFY: 0, LEFT: 1, RIGHT: 2, CENTER: 3, DISTRIBUTE: 4, DISTRIBUTE_SPACE: 4 };

const hu = (px: number) => Math.round(px * HWPUNIT_PER_PX);

/** What a character shape says, in the terms the HTML renderer shows it in. */
interface CharState {
  face: string;
  height: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  spacing: number;
}

/** What a paragraph shape says, in HWPUNIT, as the HTML renderer reads it (the HwpUnitChar values when there are two). */
interface ParaState {
  align: number;
  left: number;
  right: number;
  indent: number;
  prev: number;
  next: number;
  lineType: string;
  line: number;
}

type CharChange = Partial<Omit<CharState, 'face'>> & { font?: string };
type ParaChange = Partial<Omit<ParaState, 'lineType'>>;

/** `rgb(r, g, b)` / `rgba(r, g, b, a)` / `#rrggbb` as `#RRGGBB`; undefined for a colour that is transparent or unreadable. */
export function cssColorToHex(css: string): string | undefined {
  const value = css.trim();
  if (/^#[0-9a-f]{6}$/i.test(value)) return value.toUpperCase();
  const m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+%?))?\s*\)$/i.exec(value);
  if (!m) return undefined;
  if (m[4] !== undefined && parseFloat(m[4]) === 0) return undefined;
  return '#' + [m[1], m[2], m[3]].map((n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** The character and paragraph shapes of one header, read and added to. */
export class ShapeBook {
  private readonly charById = new Map<string, Element>();
  private readonly paraById = new Map<string, Element>();
  private readonly charList: Element | null;
  private readonly paraList: Element | null;
  /** Per fontface language: face name → font id. Empty when the header lists its fonts the legacy way. */
  private readonly faces = new Map<string, Map<string, string>>();
  private readonly faceById = new Map<string, string>();
  private readonly derivedChars = new Map<string, string>();
  private readonly derivedParas = new Map<string, string>();
  /** How many shapes were added. */
  added = { chars: 0, paras: 0, fonts: 0 };

  constructor(private readonly header: Document) {
    const root = header.documentElement!;
    this.charList = find(root, 'charProperties');
    this.paraList = find(root, 'paraProperties');
    for (const el of this.charList ? children(this.charList, 'charPr') : []) this.charById.set(attr(el, 'id'), el);
    for (const el of this.paraList ? children(this.paraList, 'paraPr') : []) this.paraById.set(attr(el, 'id'), el);
    for (const face of findAll(root, 'fontface')) {
      const lang = attr(face, 'lang').toUpperCase();
      if (!lang) continue;
      const names = new Map<string, string>();
      for (const font of children(face, 'font')) {
        const id = attr(font, 'id');
        const name = attr(font, 'face') || attr(font, 'name');
        if (!names.has(name)) names.set(name, id);
        if (lang === 'HANGUL') this.faceById.set(id, name);
      }
      this.faces.set(lang, names);
    }
  }

  hasChar(id: string): boolean {
    return this.charById.has(id);
  }

  charState(id: string): CharState | undefined {
    const el = this.charById.get(id);
    if (!el) return undefined;
    const fontRef = find(el, 'fontRef');
    const underline = find(el, 'underline');
    const strike = find(el, 'strikeout');
    const spacing = find(el, 'spacing');
    return {
      face: fontRef ? (this.faceById.get(attr(fontRef, 'hangul')) ?? '') : '',
      height: intAttr(el, 'height', 1000),
      bold: find(el, 'bold') !== null || attr(el, 'bold') === '1',
      italic: find(el, 'italic') !== null || attr(el, 'italic') === '1',
      underline: !!underline && attr(underline, 'type', 'BOTTOM') === 'BOTTOM',
      strike: !!strike && attr(strike, 'shape', 'NONE') !== 'NONE',
      color: (attr(el, 'textColor', '#000000') || '#000000').toUpperCase(),
      spacing: spacing ? intAttr(spacing, 'hangul', 0) : 0
    };
  }

  /** The changes `look` asks of character shape `id`, or null when it already looks that way. */
  charChange(id: string, look: HwpxLook): CharChange | null {
    const state = this.charState(id);
    if (!state) return null;
    const change: CharChange = {};
    const font = look.font.trim();
    if (font && !GENERIC.has(font.toLowerCase()) && state.face && font !== state.face && this.faces.size) change.font = font;
    if (look.size > 0) {
      // A character size is kept to a tenth of a point, as 한글 sets one.
      const height = Math.round(hu(look.size) / 10) * 10;
      if (Math.abs(height - state.height) >= 10) change.height = height;
    }
    if (look.bold !== state.bold) change.bold = look.bold;
    if (look.italic !== state.italic) change.italic = look.italic;
    if (look.underline !== state.underline) change.underline = look.underline;
    // Strikeout is only ever added: the HTML renderer does not draw one, so its absence in the HTML says nothing.
    if (look.strike && !state.strike) change.strike = true;
    const color = cssColorToHex(look.color);
    if (color && color !== state.color) change.color = color;
    if (look.size > 0) {
      const spacing = Math.max(SPACING_MIN, Math.min(SPACING_MAX, Math.round((look.spacing / look.size) * 100)));
      // The renderer writes letter spacing to a hundredth of a millimetre, which can move it by a percent.
      if (Math.abs(spacing - state.spacing) > 1) change.spacing = spacing;
    }
    return Object.keys(change).length ? change : null;
  }

  /** The character shape that is `id` changed as `look` asks: `id` itself when nothing changes. */
  deriveChar(id: string, look: HwpxLook): string {
    const change = this.charChange(id, look);
    if (!change || !this.charList) return id;
    const key = `${id}|${JSON.stringify(change)}`;
    const known = this.derivedChars.get(key);
    if (known) return known;
    const base = this.charById.get(id)!;
    const copy = base.cloneNode(true) as Element;
    const newId = String(this.nextId(this.charById));
    copy.setAttribute('id', newId);
    if (change.height !== undefined) copy.setAttribute('height', String(change.height));
    if (change.color !== undefined) copy.setAttribute('textColor', change.color);
    if (change.font !== undefined) {
      const fontRef = find(copy, 'fontRef');
      if (fontRef) for (let i = 0; i < LANGS.length; i++) if (fontRef.hasAttribute(LANGS[i])) fontRef.setAttribute(LANGS[i], this.fontId(FONTFACE_LANGS[i], change.font));
    }
    if (change.spacing !== undefined) {
      const spacing = find(copy, 'spacing');
      if (spacing) for (const lang of LANGS) if (spacing.hasAttribute(lang)) spacing.setAttribute(lang, String(change.spacing));
    }
    if (change.italic !== undefined) this.toggle(copy, 'italic', change.italic);
    if (change.bold !== undefined) this.toggle(copy, 'bold', change.bold);
    if (change.underline !== undefined) {
      let underline = find(copy, 'underline');
      if (!underline) underline = this.child(copy, 'underline');
      underline.setAttribute('type', change.underline ? 'BOTTOM' : 'NONE');
      if (!underline.getAttribute('shape')) underline.setAttribute('shape', 'SOLID');
      if (change.underline) underline.setAttribute('color', change.color ?? attr(copy, 'textColor', '#000000'));
    }
    if (change.strike) {
      let strike = find(copy, 'strikeout');
      if (!strike) strike = this.child(copy, 'strikeout');
      strike.setAttribute('shape', 'SOLID');
      strike.setAttribute('color', change.color ?? attr(copy, 'textColor', '#000000'));
    }
    this.charList.appendChild(copy);
    this.charById.set(newId, copy);
    this.charList.setAttribute('itemCnt', String(this.charById.size));
    this.derivedChars.set(key, newId);
    this.added.chars++;
    return newId;
  }

  /** The character shape that is `id` at another size, for a paragraph with no characters to say more. */
  deriveCharSize(id: string, px: number): string {
    const state = this.charState(id);
    if (!state || !(px > 0)) return id;
    const color = state.color;
    return this.deriveChar(id, {
      font: state.face,
      size: px,
      bold: state.bold,
      italic: state.italic,
      underline: state.underline,
      strike: state.strike,
      color,
      spacing: (state.spacing / 100) * px,
      lineHeight: 0
    });
  }

  paraState(id: string): ParaState | undefined {
    const el = this.paraById.get(id);
    if (!el) return undefined;
    const align = find(el, 'align');
    // The first margin is the HwpUnitChar case where a paraPr has two: the values the renderer reads.
    const margin = find(el, 'margin');
    const value = (name: string) => {
      const child = margin ? find(margin, name) : null;
      return child ? intAttr(child, 'value', 0) : 0;
    };
    const line = find(el, 'lineSpacing');
    return {
      align: ALIGN_NUMBER[attr(align ?? el, align ? 'horizontal' : 'align', 'JUSTIFY').toUpperCase()] ?? 0,
      left: value('left'),
      right: value('right'),
      indent: value('intent'),
      prev: value('prev'),
      next: value('next'),
      lineType: line ? attr(line, 'type', 'PERCENT').toUpperCase() : 'PERCENT',
      line: line ? intAttr(line, 'value', 160) : 160
    };
  }

  /** The changes a paragraph laid out as `look`, with runs `runs`, asks of paragraph shape `id`; null when none. */
  paraChange(id: string, look: HwpxParaLook, runs: HwpxRunLook[]): ParaChange | null {
    const state = this.paraState(id);
    if (!state) return null;
    const change: ParaChange = {};
    const align = cssAlign(look);
    if (align !== undefined && align !== state.align) change.align = align;
    // The first line starts at margin + padding + text-indent, every other line at margin + padding. HWP starts
    // the first line at left + indent for a positive indent, and every other line at left - indent for a
    // negative one (내어쓰기).
    const body = look.marginLeft + look.paddingLeft;
    const left = hu(look.indent >= 0 ? body : body + look.indent);
    const indent = hu(look.indent);
    const near = (a: number, b: number) => Math.abs(a - b) <= HWPUNIT_PER_PX;
    if (!near(left, state.left)) change.left = left;
    if (!near(indent, state.indent)) change.indent = indent;
    if (!near(hu(look.marginRight), state.right)) change.right = hu(look.marginRight);
    if (!near(hu(look.marginTop), state.prev)) change.prev = hu(look.marginTop);
    if (!near(hu(look.marginBottom), state.next)) change.next = hu(look.marginBottom);
    const percent = lineSpacingPercent(look, runs);
    if (percent !== undefined && Math.abs(percent - state.line) > 2) change.line = percent;
    return Object.keys(change).length ? change : null;
  }

  /** The paragraph shape that is `id` changed as the measured paragraph asks: `id` itself when nothing changes. */
  derivePara(id: string, look: HwpxParaLook, runs: HwpxRunLook[]): string {
    const change = this.paraChange(id, look, runs);
    if (!change || !this.paraList) return id;
    const key = `${id}|${JSON.stringify(change)}`;
    const known = this.derivedParas.get(key);
    if (known) return known;
    const copy = this.paraById.get(id)!.cloneNode(true) as Element;
    const newId = String(this.nextId(this.paraById));
    copy.setAttribute('id', newId);
    if (change.align !== undefined) {
      const align = find(copy, 'align');
      if (align) align.setAttribute('horizontal', ALIGN_BY_NUMBER[change.align]);
      else copy.setAttribute('align', ALIGN_BY_NUMBER[change.align]);
    }
    const sides: Array<[keyof ParaChange, string]> = [['indent', 'intent'], ['left', 'left'], ['right', 'right'], ['prev', 'prev'], ['next', 'next']];
    for (const margin of findAll(copy, 'margin')) {
      // A paraPr written by 한글 says its margins twice: in HwpUnitChar units for a reader that knows them, and
      // doubled in the default branch for one that does not. Both are kept saying the same thing.
      const scale = localName(margin.parentNode as Element) === 'default' && hasCaseSibling(margin.parentNode as Element) ? 2 : 1;
      for (const [field, name] of sides) {
        const value = change[field];
        if (value === undefined) continue;
        let side = children(margin, name)[0];
        if (!side) {
          side = copy.ownerDocument!.createElementNS(HC_NS, `hc:${name}`);
          side.setAttribute('unit', 'HWPUNIT');
          margin.appendChild(side);
        }
        side.setAttribute('value', String(Math.round(value * scale)));
      }
    }
    if (change.line !== undefined)
      for (const line of findAll(copy, 'lineSpacing')) {
        line.setAttribute('type', 'PERCENT');
        line.setAttribute('value', String(change.line));
      }
    this.paraList.appendChild(copy);
    this.paraById.set(newId, copy);
    this.paraList.setAttribute('itemCnt', String(this.paraById.size));
    this.derivedParas.set(key, newId);
    this.added.paras++;
    return newId;
  }

  /** A font's id in one language's list, adding the font to every list when the document does not have it. */
  private fontId(lang: string, name: string): string {
    if (!this.faces.get(lang)?.has(name)) this.addFont(name);
    return this.faces.get(lang)?.get(name) ?? '0';
  }

  private addFont(name: string): void {
    const root = this.header.documentElement!;
    for (const face of findAll(root, 'fontface')) {
      const lang = attr(face, 'lang').toUpperCase();
      const names = this.faces.get(lang);
      if (!names || names.has(name)) continue;
      const fonts = children(face, 'font');
      const id = String(fonts.reduce((n, f) => Math.max(n, intAttr(f, 'id', -1)), -1) + 1);
      const font = this.header.createElementNS(HH_NS, 'hh:font');
      font.setAttribute('id', id);
      font.setAttribute('face', name);
      font.setAttribute('type', 'TTF');
      font.setAttribute('isEmbedded', '0');
      face.appendChild(font);
      face.setAttribute('fontCnt', String(fonts.length + 1));
      names.set(name, id);
      if (lang === 'HANGUL') this.faceById.set(id, name);
    }
    this.added.fonts++;
  }

  private nextId(map: Map<string, Element>): number {
    let max = -1;
    for (const id of map.keys()) max = Math.max(max, Number(id) || 0);
    return max + 1;
  }

  /** A child of a charPr, created in the place OWPML's order gives it. */
  private child(charPr: Element, name: string): Element {
    const el = charPr.ownerDocument!.createElementNS(HH_NS, `hh:${name}`);
    const rank = CHAR_CHILD_ORDER.indexOf(name);
    const after = Array.from(charPr.children).find((c) => CHAR_CHILD_ORDER.indexOf(localName(c)) > rank);
    charPr.insertBefore(el, after ?? null);
    return el;
  }

  private toggle(charPr: Element, name: 'bold' | 'italic', on: boolean): void {
    const existing = children(charPr, name);
    if (on && !existing.length) this.child(charPr, name);
    if (!on) for (const el of existing) charPr.removeChild(el);
    if (!on && charPr.hasAttribute(name)) charPr.setAttribute(name, '0');
  }
}

function hasCaseSibling(el: Element): boolean {
  const parent = el.parentNode as Element | null;
  return !!parent && children(parent, 'case').length > 0;
}

/** A computed text-align as an HWP alignment, or undefined for one HWP has no counterpart for. */
function cssAlign(look: HwpxParaLook): number | undefined {
  switch (look.align) {
    case 'left':
    case 'start':
    case '-webkit-left':
      return 1;
    case 'right':
    case 'end':
    case '-webkit-right':
      return 2;
    case 'center':
    case '-webkit-center':
      return 3;
    case 'justify':
      return look.alignLast === 'justify' ? 4 : 0;
    default:
      return undefined;
  }
}

/**
 * The line spacing a paragraph was shown with, as HWP's percent of the character size.
 *
 * A browser's line height is a length, and HWP's is a share of the largest character on the line, so it is read
 * off the largest run: a unitless line height comes back as itself, and a fixed one as the share it is of that
 * run's size. An empty paragraph has only its own size to go by. A "normal" line height is the font's own and
 * says nothing HWP could keep.
 */
function lineSpacingPercent(look: HwpxParaLook, runs: HwpxRunLook[]): number | undefined {
  const text = runs.filter((r) => r.size > 0);
  const largest = text.reduce<HwpxRunLook | null>((best, r) => (!best || r.size > best.size ? r : best), null);
  const [height, size] = largest ? [largest.lineHeight, largest.size] : [look.lineHeight, look.fontSize];
  if (!(height > 0) || !(size > 0)) return undefined;
  return Math.round((height / size) * 100);
}

// ── Writing a paragraph's runs ────────────────────────────────────────────────────────────────────────────────

/**
 * Give the characters of one block the character shapes `targets` names, one per character offset of the
 * block's text, splitting runs where the shape changes inside one.
 *
 * A run keeps everything that is not text (a control, a picture, a table) where it was, in the run that held it
 * or, once that run is split, in the part it stood next to. An <hp:t> is only split when its text is plain: one
 * holding markup of its own takes the shape of its first character whole.
 */
export function restyleRuns(block: OwpParaBlock, targets: string[]): number {
  const doc = block.para.ownerDocument;
  if (!doc) return 0;
  // What each node should become: for a text node, its pieces; for a counted node, one shape.
  const plan = new Map<Element, Array<{ id: string; text?: string }>>();
  let at = 0;
  let changed = 0;
  for (const part of block.parts) {
    const start = at;
    at += part.text.length;
    if (part.picture) continue;
    const current = part.run.getAttribute('charPrIDRef') ?? '';
    const own = targets.slice(start, at);
    if (own.every((id) => id === current)) continue;
    changed++;
    const raw = part.node.textContent ?? '';
    const plain = localName(part.node) === 't' && Array.from(part.node.childNodes).every((n) => n.nodeType === 3) && raw.length === part.text.length;
    if (!plain || own.every((id) => id === own[0])) {
      plan.set(part.node, [{ id: own[0] ?? current }]);
      continue;
    }
    const pieces: Array<{ id: string; text: string }> = [];
    for (let i = 0; i < own.length; i++) {
      const last = pieces[pieces.length - 1];
      if (last && last.id === own[i]) last.text += raw[i];
      else pieces.push({ id: own[i], text: raw[i] });
    }
    plan.set(part.node, pieces);
  }
  if (!changed) return 0;
  const runs = new Set(block.parts.filter((p) => plan.has(p.node)).map((p) => p.run));
  for (const run of runs) {
    const original = run.getAttribute('charPrIDRef') ?? '';
    // The run's children in order, each with the shape it should sit in; null keeps to its neighbour.
    const sequence: Array<{ id: string | null; node: Node }> = [];
    for (const node of Array.from(run.childNodes)) {
      const pieces = node.nodeType === 1 ? plan.get(node as Element) : undefined;
      if (!pieces) {
        sequence.push({ id: node.nodeType === 1 && ['t', 'lineBreak', 'tab'].includes(localName(node as Element)) ? original : null, node });
        continue;
      }
      if (pieces.length === 1 && pieces[0].text === undefined) {
        sequence.push({ id: pieces[0].id, node });
        continue;
      }
      for (const piece of pieces) {
        const t = doc.createElementNS(HP_NS, 'hp:t');
        t.appendChild(doc.createTextNode(piece.text ?? ''));
        sequence.push({ id: piece.id, node: t });
      }
      run.removeChild(node);
    }
    // A node that keeps to its neighbour takes the shape before it, or the first one after it.
    let previous: string | null = null;
    for (const item of sequence) {
      if (item.id === null) item.id = previous;
      else previous = item.id;
    }
    const firstId = sequence.find((s) => s.id !== null)?.id ?? original;
    for (const item of sequence) if (item.id === null) item.id = firstId;
    // Regroup: the first group stays in the run itself, each further one in a copy of it placed after.
    while (run.firstChild) run.removeChild(run.firstChild);
    let target = run;
    let targetId: string = sequence[0]?.id ?? original;
    target.setAttribute('charPrIDRef', targetId);
    for (const item of sequence) {
      const id = item.id ?? targetId;
      if (id !== targetId) {
        const next = run.cloneNode(false) as Element;
        next.setAttribute('charPrIDRef', id);
        target.parentNode!.insertBefore(next, target.nextSibling);
        target = next;
        targetId = id;
      }
      target.appendChild(item.node);
    }
  }
  return changed;
}

/** What carrying the formatting changed. */
export interface Restyled {
  /** Paragraphs whose runs took another character shape somewhere. */
  runs: number;
  /** Paragraphs that took another paragraph shape. */
  paragraphs: number;
  /** Paragraphs whose measured text did not match the document's, so only their paragraph shape was carried. */
  unmatched: number;
  /** Paragraphs that changed at all. */
  formatted: number;
}

/**
 * Carry the measured formatting of each edited paragraph into the paragraph that now holds it.
 *
 * `pairs` is every OWPML paragraph with the edited block written into it (html-apply.ts `carry`), the block
 * carrying the style MEASURE_SCRIPT computed. The characters are only restyled when the paragraph's text is the
 * block's text character for character, since the style is given by character offset.
 */
export function carryFormatting(book: ShapeBook, pairs: Array<{ para: Element; chunk: number; chunks: number; style: { runs: HwpxRunLook[]; para: HwpxParaLook } }>): Restyled {
  const out: Restyled = { runs: 0, paragraphs: 0, unmatched: 0, formatted: 0 };
  const touched = new Set<Element>();
  for (const { para, chunk, chunks, style } of pairs) {
    if (chunks === 1) {
      const current = para.getAttribute('paraPrIDRef') ?? '';
      const next = current ? book.derivePara(current, style.para, style.runs) : current;
      if (next !== current) {
        para.setAttribute('paraPrIDRef', next);
        out.paragraphs++;
        touched.add(para);
      }
    }
    const block = owpmlParagraph(para)[chunks === 1 ? 0 : chunk];
    if (!block || block.kind !== 'para') continue;
    if (!block.parts.length) {
      // An empty paragraph is as tall as its first run's character size, which is all there is to carry.
      const run = children(para, 'run')[0];
      const id = run?.getAttribute('charPrIDRef') ?? '';
      if (run && !style.runs.length && book.hasChar(id)) {
        const next = book.deriveCharSize(id, style.para.fontSize);
        if (next !== id) {
          run.setAttribute('charPrIDRef', next);
          out.runs++;
          touched.add(para);
        }
      }
      continue;
    }
    const text = block.parts.map((p) => p.text).join('');
    const length = style.runs.length ? style.runs[style.runs.length - 1].end : 0;
    if (length !== text.length) {
      out.unmatched++;
      continue;
    }
    const targets: string[] = new Array(text.length);
    let offset = 0;
    for (const part of block.parts) {
      const id = part.run.getAttribute('charPrIDRef') ?? '';
      for (let i = 0; i < part.text.length; i++) targets[offset + i] = id;
      offset += part.text.length;
    }
    for (const run of style.runs)
      for (let i = run.start; i < run.end && i < targets.length; i++) if (book.hasChar(targets[i])) targets[i] = book.deriveChar(targets[i], run);
    if (restyleRuns(block, targets)) {
      out.runs++;
      touched.add(para);
    }
  }
  out.formatted = touched.size;
  return out;
}
