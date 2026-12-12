// Builds minimal synthetic HWPX packages for renderer tests (no real documents).
import 'fake-indexeddb/auto';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';

globalThis.DOMParser ??= DOMParser;
globalThis.XMLSerializer ??= XMLSerializer;

const NS = 'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" ' +
  'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section"';

/** One border side: [type, width, color]. */
const side = (name, [type, width, color]) => `<hh:${name}Border type="${type}" width="${width}" color="${color}"/>`;

/**
 * borderFill({ id, left, right, top, bottom, brush }) — brush is the raw inner XML of <hc:fillBrush>.
 */
export function borderFill({ id, left = ['NONE', '0.1 mm', '#000000'], right = left, top = left, bottom = left, brush = '' }) {
  return `<hh:borderFill id="${id}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">` +
    `<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>` +
    side('left', left) + side('right', right) + side('top', top) + side('bottom', bottom) +
    (brush ? `<hc:fillBrush>${brush}</hc:fillBrush>` : '') + `</hh:borderFill>`;
}

/** Header with one font, charPr 0 (10pt) and charPr 1 (height given), paraPr 0, plus the given borderFills. */
export function headerXml(borderFills, { smallCharHeight = 100 } = {}) {
  const charPr = (id, h) => `<hh:charPr id="${id}" height="${h}" textColor="#000000" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1">` +
    `<hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>` +
    `<hh:ratio hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>` +
    `<hh:spacing hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>` +
    `<hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>` +
    `<hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/></hh:charPr>`;
  return `<?xml version="1.0" encoding="UTF-8"?><hh:head ${NS} version="1.4" secCnt="1"><hh:refList>` +
    `<hh:fontfaces itemCnt="2"><hh:fontface lang="HANGUL" fontCnt="1"><hh:font id="0" face="Test Sans" type="TTF" isEmbedded="0"/></hh:fontface>` +
    `<hh:fontface lang="LATIN" fontCnt="1"><hh:font id="0" face="Test Sans" type="TTF" isEmbedded="0"/></hh:fontface></hh:fontfaces>` +
    `<hh:borderFills itemCnt="${borderFills.length}">${borderFills.join('')}</hh:borderFills>` +
    `<hh:charProperties itemCnt="2">${charPr(0, 1000)}${charPr(1, smallCharHeight)}</hh:charProperties>` +
    `<hh:paraProperties itemCnt="1"><hh:paraPr id="0" tabPrIDRef="0" condense="0"><hh:align horizontal="LEFT" vertical="BASELINE"/>` +
    `<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>` +
    `<hh:lineSpacing type="PERCENT" value="100" unit="HWPUNIT"/></hh:paraPr></hh:paraProperties>` +
    `<hh:styles itemCnt="1"><hh:style id="0" type="PARA" name="바탕글" engName="Normal" paraPrIDRef="0" charPrIDRef="0" nextStyleIDRef="0" langID="1042" lockForm="0"/></hh:styles>` +
    `</hh:refList></hh:head>`;
}

/** An empty paragraph in charPr `charPr` whose line is `vertsize` HWPUNIT tall. */
export function emptyPara(charPr, vertsize, horzsize = 10000) {
  return `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="${charPr}"/>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="${vertsize}" textheight="${vertsize}" baseline="${Math.round(vertsize * 0.85)}" spacing="0" horzpos="0" horzsize="${horzsize}" flags="393216"/></hp:linesegarray></hp:p>`;
}

/** A paragraph holding `text` in charPr 0. */
export function textPara(text, horzsize = 10000) {
  return `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>${text}</hp:t></hp:run>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="${horzsize}" flags="393216"/></hp:linesegarray></hp:p>`;
}

/**
 * Table of `rows` (arrays of cells). Each cell: { bf, w, h, margin = 0, para, colSpan = 1, col }.
 * `caption`: { side, gap, width, text, vertAlign } for an hp:caption.
 * The table sits in a treat-as-char run of the first body paragraph.
 */
export function tableXml({ rows, tableBf = 1, outMargin = 0, caption, colCnt: cols }) {
  const colCnt = cols ?? rows[0].reduce((s, c) => s + (c.colSpan ?? 1), 0);
  const width = rows[0].reduce((s, c) => s + c.w, 0);
  const height = rows.reduce((s, r) => s + r[0].h, 0);
  const trs = rows.map((r, ri) => `<hp:tr>` + r.map((c, i) => {
    const m = c.margin ?? 0;
    const ci = c.col ?? r.slice(0, i).reduce((s, x) => s + (x.colSpan ?? 1), 0);
    return `<hp:tc name="" header="0" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="${c.bf}">` +
      `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">` +
      (c.para ?? emptyPara(0, 1000, c.w)) + `</hp:subList>` +
      `<hp:cellAddr colAddr="${ci}" rowAddr="${ri}"/><hp:cellSpan colSpan="${c.colSpan ?? 1}" rowSpan="1"/>` +
      `<hp:cellSz width="${c.w}" height="${c.h}"/><hp:cellMargin left="${m}" right="${m}" top="${m}" bottom="${m}"/></hp:tc>`;
  }).join('') + `</hp:tr>`).join('');
  return `<hp:tbl id="1" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="${rows.length}" colCnt="${colCnt}" cellSpacing="0" borderFillIDRef="${tableBf}" noAdjust="0">` +
    `<hp:sz width="${width}" widthRelTo="ABSOLUTE" height="${height}" heightRelTo="ABSOLUTE" protect="0"/>` +
    `<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>` +
    `<hp:outMargin left="${outMargin}" right="${outMargin}" top="${outMargin}" bottom="${outMargin}"/>` +
    (caption ? `<hp:caption side="${caption.side}" fullSz="0" width="${caption.width ?? 0}" gap="${caption.gap ?? 850}" lastWidth="${width}">` +
      `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${caption.vertAlign ?? 'TOP'}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">` +
      textPara(caption.text, width) + `</hp:subList></hp:caption>` : '') +
    `<hp:inMargin left="0" right="0" top="0" bottom="0"/>` +
    trs + `</hp:tbl>`;
}

/** Section whose single paragraph holds `inner` (e.g. a table) on a line `height` HWPUNIT tall. */
export function sectionXml(inner, { width = 48000, height = 2000 } = {}) {
  return `<?xml version="1.0" encoding="UTF-8"?><hs:sec ${NS}>` +
    `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">` +
    `<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" tabStopVal="4000" tabStopUnit="HWPUNIT" outlineShapeIDRef="1" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">` +
    `<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY"><hp:margin header="0" footer="0" gutter="0" left="5669" right="5669" top="5669" bottom="5669"/></hp:pagePr></hp:secPr>` +
    inner + `<hp:t/></hp:run>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="${height}" textheight="${height}" baseline="${Math.round(height * 0.85)}" spacing="0" horzpos="0" horzsize="${width}" flags="393216"/></hp:linesegarray></hp:p>` +
    `</hs:sec>`;
}

/**
 * A complete package, not just the two parts the renderer reads: a reader looks a section up by its
 * content.hpf item id ("section0"), so a fixture without the manifest is not a package it would open.
 */
export async function hwpxZip(header, section, { binData = {}, manifestPictures = true } = {}) {
  const zip = new JSZip();
  zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
  zip.file('version.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="0" buildNumber="1" os="1" xmlVersion="1.4" application="hwp2svg"/>');
  zip.file('settings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app"><ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/></ha:HWPApplicationSetting>');
  zip.file('META-INF/container.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container"><ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/></ocf:rootfiles></ocf:container>');
  zip.file('Contents/content.hpf',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="" id="">' +
    '<opf:metadata><opf:language>ko</opf:language></opf:metadata>' +
    '<opf:manifest><opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>' +
    '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>' +
    '<opf:item id="settings" href="settings.xml" media-type="application/xml"/>' +
    (manifestPictures ? Object.keys(binData).map((name) => {
      const ext = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
      const media = ext === 'png' ? 'image/png' : ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : 'application/octet-stream';
      return `<opf:item id="${name.slice(0, name.lastIndexOf('.'))}" href="BinData/${name}" media-type="${media}" isEmbeded="1"/>`;
    }).join('') : '') +
    '</opf:manifest>' +
    '<opf:spine><opf:itemref idref="header" linear="yes"/><opf:itemref idref="section0" linear="yes"/></opf:spine></opf:package>');
  zip.file('Contents/header.xml', header);
  zip.file('Contents/section0.xml', section);
  for (const [name, bytes] of Object.entries(binData)) zip.file(`BinData/${name}`, bytes);
  const buf = await zip.generateAsync({ type: 'uint8array' });
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

let n = 0;
/** Open the package with the built library and return { svg: string[], html: string }. */
export async function render(header, section, options) {
  const { HwpxDocument } = await import('../dist/index.js');
  const doc = await HwpxDocument.open(await hwpxZip(header, section, options), `test-${process.pid}-${n++}`);
  try {
    return { svg: doc.renderAllPages(), html: doc.renderHtml({ full: true, title: 't' }) };
  } finally {
    await doc.close();
  }
}
