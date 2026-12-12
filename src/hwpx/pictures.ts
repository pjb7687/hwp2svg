import * as fs from '../fs/idb-fs.js';
import { binDataItemId, children } from '../renderer/svg-utils.js';
import { picXml, pictureItem } from '../hwp/hwp-xml.js';
import { HP_NS } from './line-layout.js';

// Putting a picture into a document that did not have one.
//
// A picture lives in three places at once, and a reader needs all three: the bytes in BinData, an item in
// Contents/content.hpf naming that file (carrying isEmbeded="1", the format's own spelling, without which the
// picture is dropped), and an <hp:pic> in the text whose <hc:img binaryItemIDRef> is that item's id. Writing
// any one of them alone leaves a document that opens without its pictures.

/** A picture to put in, as the edited HTML described it. */
export interface PictureToAdd {
  /** The image's own bytes, from a data: URI. */
  bytes: Uint8Array;
  /** The file extension its type calls for. */
  extension: string;
  /** How big it is drawn, in HWPUNIT. */
  width: number;
  height: number;
}

/** The signature the bytes actually start with, or undefined when they are not an image this format carries. */
function sniff(bytes: Uint8Array): string | undefined {
  const starts = (...sig: number[]) => sig.every((b, i) => bytes[i] === b);
  if (starts(0x89, 0x50, 0x4e, 0x47)) return 'png';
  if (starts(0xff, 0xd8, 0xff)) return 'jpg';
  if (starts(0x47, 0x49, 0x46, 0x38)) return 'gif';
  if (starts(0x42, 0x4d)) return 'bmp';
  if (starts(0x49, 0x49, 0x2a, 0x00) || starts(0x4d, 0x4d, 0x00, 0x2a)) return 'tif';
  if (starts(0x52, 0x49, 0x46, 0x46) && [0x57, 0x45, 0x42, 0x50].every((b, i) => bytes[8 + i] === b)) return 'webp';
  const head = new TextDecoder().decode(bytes.subarray(0, 300)).trimStart();
  if (head.startsWith('<svg') || head.startsWith('<?xml')) return 'svg';
  return undefined;
}

/**
 * The bytes a `data:` URI carries, with the extension they turn out to need.
 *
 * The extension comes from what the bytes actually are, never from what the URI claims. A reader checks a
 * picture's signature against its extension and refuses the file when they disagree, and an edited document's
 * image is whatever was put into it, so bytes that are not a picture at all are not written as one.
 */
export function decodeDataUri(uri: string): { bytes: Uint8Array; extension: string } | undefined {
  const match = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(uri.trim());
  if (!match) return undefined;
  const [, mime, isBase64, payload] = match;
  let bytes: Uint8Array;
  try {
    if (isBase64) {
      const binary = typeof atob === 'function' ? atob(payload) : '';
      if (!binary) return undefined;
      bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    } else bytes = new TextEncoder().encode(decodeURIComponent(payload));
  } catch {
    return undefined;
  }
  if (!bytes.length) return undefined;
  void mime;
  const extension = sniff(bytes);
  return extension ? { bytes, extension } : undefined;
}

/** The next free picture id in a document: one past the highest its BinData already uses. */
export async function nextBinDataId(docId: string): Promise<number> {
  const paths = await fs.readDir(docId, 'BinData/');
  let highest = 0;
  for (const path of paths) {
    const match = /^BinData\/BIN([0-9A-Fa-f]+)\./.exec(path);
    if (match) highest = Math.max(highest, parseInt(match[1], 16));
  }
  return highest + 1;
}

/**
 * Write a picture's bytes into the document and name it in the manifest. Returns the id the text refers to it by.
 *
 * The manifest is the part a reader looks a picture up through, so it is written in the same step as the file:
 * there is no state in which the bytes are there and the item is not.
 */
export async function addPicture(docId: string, picture: PictureToAdd, binDataId: number): Promise<string> {
  const id = binDataItemId(binDataId);
  const path = `BinData/${id}.${picture.extension}`;
  await fs.writeFile(docId, path, picture.bytes);
  const hpf = await fs.readFileAsString(docId, 'Contents/content.hpf').catch(() => '');
  if (hpf.includes('</opf:manifest>') && !hpf.includes(`href="${path}"`))
    await fs.writeFile(docId, 'Contents/content.hpf', hpf.replace('</opf:manifest>', `${pictureItem(path)}</opf:manifest>`));
  return id;
}

/**
 * Put a picture into a paragraph, inline with its text.
 *
 * It goes in a run of its own holding the picture and an empty <hp:t>, which is the shape a reader's own saved
 * documents use for a paragraph with an object in it, and the run takes the paragraph's own character shape so
 * the line it sits on keeps its metrics. In front of the layout cache, because that is not text.
 */
export function insertPicture(para: Element, binDataId: number, picture: PictureToAdd): void {
  const doc = para.ownerDocument;
  if (!doc) return;
  const Parser = (globalThis as unknown as { DOMParser: typeof DOMParser }).DOMParser;
  const xml = picXml({ id: binDataId, binDataId, width: picture.width, height: picture.height, treatAsChar: true, textWrap: 'SQUARE' });
  const parsed = new Parser().parseFromString(`<hp:pw xmlns:hp="${HP_NS}" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core">${xml}</hp:pw>`, 'text/xml');
  const pic = parsed.documentElement?.firstChild;
  if (!pic) return;
  const run = doc.createElementNS(HP_NS, 'hp:run');
  const charPr = children(para, 'run')[0]?.getAttribute('charPrIDRef');
  if (charPr) run.setAttribute('charPrIDRef', charPr);
  run.appendChild(doc.importNode(pic, true));
  run.appendChild(doc.createElementNS(HP_NS, 'hp:t'));
  para.insertBefore(run, children(para, 'linesegarray')[0] ?? null);
}
