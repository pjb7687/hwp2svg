import JSZip from 'jszip';
import * as fs from '../fs/idb-fs.js';

// Writing an OWPML package. The order and the compression of the entries are part of the format: `mimetype`
// goes first and uncompressed, the way OPC, ODF and EPUB all ask for it. Measurements on real documents say
// 한글 opens a package that breaks that rule as well, and saves files that break it itself, so this is
// correctness rather than a condition for opening the file — when a document will not open, the cause is far
// more likely to be Contents/content.hpf (its manifest, its spine, or a section id) than this.

/** The media type every HWPX package declares. */
export const HWPX_MIMETYPE = 'application/hwp+zip';

/**
 * The timestamp every entry is written with, so packaging the same document twice gives the same bytes.
 *
 * A ZIP entry's date is not part of what an HWPX means, and stamping the clock into it would make every write
 * of an unchanged document a different file: a caller that builds the download on demand could not tell one
 * from the next, and nothing could be cached or compared by its bytes. The DOS epoch the format starts at is
 * the conventional choice for output meant to be reproducible.
 */
const FIXED_DATE = new Date(Date.UTC(1980, 0, 1, 0, 0, 0));

/**
 * The virtual file system of `docId`, packaged as .hwpx bytes.
 *
 * `extra` adds or replaces parts by path, for the parts a package must hold but the converter does not write.
 */
export async function packageHwpx(docId: string, extra: Record<string, Uint8Array | string> = {}): Promise<Uint8Array> {
  const paths = (await fs.readDir(docId, '')).filter((p) => !p.endsWith('/'));
  const zip = new JSZip();
  // First, and stored: the reader is meant to find the media type in the archive's own header.
  const mimetype = paths.includes('mimetype') ? await fs.readFile(docId, 'mimetype') : HWPX_MIMETYPE;
  zip.file('mimetype', mimetype, { compression: 'STORE', date: FIXED_DATE });
  for (const path of paths) {
    if (path === 'mimetype') continue;
    if (path in extra) continue;
    zip.file(path, await fs.readFile(docId, path), { date: FIXED_DATE });
  }
  for (const [path, data] of Object.entries(extra)) {
    if (path === 'mimetype') continue;
    zip.file(path, data, { date: FIXED_DATE });
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Every entry of a package by name, with the size of its contents.
 *
 * Comparing the names a written document holds with the names its original held is the cheapest way to catch a
 * part that quietly went missing; comparing only how many there are misses a part that was replaced by another.
 */
export async function hwpxEntries(data: ArrayBuffer | Uint8Array): Promise<Map<string, number>> {
  const zip = await JSZip.loadAsync(data);
  const out = new Map<string, number>();
  for (const [path, file] of Object.entries(zip.files)) {
    if (file.dir) continue;
    out.set(path, (await file.async('uint8array')).length);
  }
  return out;
}

/**
 * The embedded pictures a package carries that its manifest does not name.
 *
 * 한글 finds an embedded picture through Contents/content.hpf: an <opf:item> for the file, carrying
 * isEmbeded="1". This library's HWP converter extracts a document's pictures into BinData but writes no such
 * item, and its own loader finds them by their BIN#### name instead, so the HTML and the SVG show a picture the
 * .hwpx may well open without. Until the converter registers them, they are at least counted and reported.
 */
export function unregisteredBinData(entries: Map<string, number>, contentHpf: string): string[] {
  const named = new Set([...contentHpf.matchAll(/<opf:item\b[^>]*\bhref="([^"]*)"/g)].map((m) => m[1]));
  return [...entries.keys()].filter((name) => /^BinData\//.test(name) && !named.has(name));
}

/** The parts of a package that no HWPX may be without, as a reader looks for them. */
const REQUIRED = ['mimetype', 'META-INF/container.xml', 'Contents/content.hpf', 'Contents/header.xml', 'Contents/section0.xml'];

/**
 * What is wrong with a package, as a list of reasons, or an empty list when nothing is.
 *
 * These are the conditions a reader is known to insist on: the parts that must be present, the media type, and
 * the manifest. 한글 looks a section up by its manifest id — `section0`, `section1`, in that order, not by the
 * part's file name and not by the spine — so a package whose sections are not named that way does not open at
 * all. A manifest href is resolved against the package root, so one written relative to META-INF, or with a
 * leading slash, loses the part it points at.
 */
export function hwpxPackageFaults(entries: Map<string, number>, contentHpf: string): string[] {
  const faults: string[] = [];
  for (const part of REQUIRED) if (!entries.has(part)) faults.push(`missing ${part}`);
  const items = [...contentHpf.matchAll(/<opf:item\b([^>]*)\/?>/g)].map((m) => ({
    id: /\bid="([^"]*)"/.exec(m[1])?.[1] ?? '',
    href: /\bhref="([^"]*)"/.exec(m[1])?.[1] ?? ''
  }));
  if (!items.length) faults.push('Contents/content.hpf lists no item');
  for (const item of items) {
    if (!item.id) faults.push(`a content.hpf item has no id (href ${item.href || '?'})`);
    if (item.href.startsWith('/') || item.href.startsWith('../')) faults.push(`content.hpf href is not relative to the package root: ${item.href}`);
    else if (item.href && !entries.has(item.href)) faults.push(`content.hpf names a part the package does not hold: ${item.href}`);
  }
  // Sections are found by the id, so every section part needs an item called sectionN, from 0 upwards.
  const sections = [...entries.keys()].filter((name) => /^Contents\/section\d+\.xml$/.test(name)).length;
  for (let i = 0; i < sections; i++) if (!items.some((item) => item.id === `section${i}`)) faults.push(`content.hpf has no item id "section${i}"`);
  // A chart registered in the manifest crashes 한글; charts are carried in the package only.
  for (const item of items) if (/^Chart\//.test(item.href)) faults.push(`a chart must not be registered in content.hpf: ${item.href}`);
  return faults;
}
