// Carrying an edit's formatting, rows, tables and pictures into the .hwpx (src/hwpx/format-apply.ts,
// html-apply.ts). Every document here is a synthetic package; the measurements are written by hand in the shape
// MEASURE_SCRIPT returns, since there is no browser in these tests.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { borderFill, headerXml, tableXml, sectionXml, textPara, hwpxZip } from './hwpx-fixture.mjs';

const SOLID = ['SOLID', '0.12 mm', '#000000'];
const plainHeader = () => headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: SOLID, right: SOLID, top: SOLID, bottom: SOLID })]);

/**
 * The header 한글 itself writes: the paragraph shape's margins inside an hp:switch, once in HwpUnitChar units
 * and once doubled in the default branch.
 */
const switchHeader = () =>
  plainHeader().replace(
    /<hh:margin>[\s\S]*?<\/hh:margin><hh:lineSpacing [^>]*\/>/,
    '<hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">' +
      '<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>' +
      '<hh:lineSpacing type="PERCENT" value="160" unit="HWPUNIT"/></hp:case><hp:default>' +
      '<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>' +
      '<hh:lineSpacing type="PERCENT" value="160" unit="HWPUNIT"/></hp:default></hp:switch>'
  );

/** A section of body paragraphs after the one holding the section's own settings. */
const body = (...paras) => sectionXml('').replace('</hs:sec>', `${paras.join('')}</hs:sec>`);

let n = 0;
async function open(section, header = plainHeader()) {
  const { HwpxDocument } = await import('../dist/index.js');
  return HwpxDocument.open(await hwpxZip(header, section), `format-${process.pid}-${n++}`);
}

const part = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name).async('text');

/** charPr 0 of the fixture as a browser shows it: Test Sans, 10pt, black. */
const PLAIN = { font: 'Test Sans', size: 40 / 3, bold: false, italic: false, underline: false, strike: false, color: 'rgb(0, 0, 0)', spacing: 0, lineHeight: 40 / 3 };
/** paraPr 0 of the fixture: left aligned, 100% line spacing, no margins. */
const PARA = { align: 'left', alignLast: 'auto', lineHeight: 16, fontSize: 16, indent: 0, marginLeft: 0, marginRight: 0, paddingLeft: 0, marginTop: 0, marginBottom: 0 };

/**
 * A measurement of `html` in the shape MEASURE_SCRIPT returns: one block per <p> in document order, each one
 * line long and styled as the fixture's own shapes unless `styles` gives the block (by its text) other runs or
 * another paragraph look. `line` is the line spacing the header gives, as a factor.
 */
function measured(html, styles = {}, line = 1) {
  const texts = [...html.matchAll(/<p\b[^>]*>([\s\S]*?)<\/p>/g)].map((m) =>
    m[1].replace(/<br\/?>/g, '\n').replace(/<[^>]+>/g, '').replace(/​|&#8203;/g, '').replace(/&amp;/g, '&')
  );
  return {
    contentHeight: 20,
    blocks: texts.map((text) => {
      const own = styles[text] ?? {};
      const runs = (own.runs ?? [{ start: 0, end: text.length }]).map((r) => ({ ...PLAIN, lineHeight: PLAIN.size * line, ...r }));
      // The renderer gives an empty paragraph the size of its first run.
      const para = text ? { ...PARA, lineHeight: 16 * line } : { ...PARA, fontSize: PLAIN.size, lineHeight: PLAIN.size * line };
      return {
        text,
        width: 600,
        lines: [{ start: 0, top: 0, left: 0, width: 100, height: 20, baseline: 16, textHeight: 20 }],
        style: { runs: text.length ? runs : [], para: { ...para, ...(own.para ?? {}) } }
      };
    })
  };
}

const charPrs = (header) => [...header.matchAll(/<hh:charPr [^>]*>[\s\S]*?<\/hh:charPr>/g)].map((m) => m[0]);
const paraPrs = (header) => [...header.matchAll(/<hh:paraPr [^>]*>[\s\S]*?<\/hh:paraPr>/g)].map((m) => m[0]);
const runsOf = (section, text) => {
  const at = section.indexOf(text);
  const start = section.lastIndexOf('<hp:p ', at);
  const para = section.slice(start, section.indexOf('</hp:p>', at));
  return [...para.matchAll(/<hp:run charPrIDRef="(\d+)">([\s\S]*?)<\/hp:run>/g)].map((m) => ({ id: m[1], text: m[2].replace(/<[^>]+>/g, '') }));
};

test('a word made bold in the edit is bold in the .hwpx, in a run of its own, and the rest keeps its shape', async () => {
  const doc = await open(body(textPara('보통 굵게 보통')));
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html, { '보통 굵게 보통': { runs: [{ start: 0, end: 3 }, { start: 3, end: 5, bold: true }, { start: 5, end: 8 }] } });
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    assert.equal(out.applied.formatted, 1);
    const header = await part(out.bytes, 'Contents/header.xml');
    const section = await part(out.bytes, 'Contents/section0.xml');
    const runs = runsOf(section, '보통 ');
    assert.deepEqual(runs.map((r) => r.text), ['보통 ', '굵게', ' 보통']);
    assert.equal(runs[0].id, '0');
    assert.equal(runs[2].id, '0');
    const bold = charPrs(header).find((c) => c.includes(`id="${runs[1].id}"`));
    assert.ok(bold, 'the new character shape is in the header');
    // A copy of the shape it replaced, with only the weight changed, its children in OWPML's order.
    assert.match(bold, /<hh:offset [^>]*\/><hh:bold\/>/);
    assert.match(bold, /height="1000"/);
    assert.match(header, /<hh:charProperties itemCnt="3">/);
    // The text is all there and reads back in the order it was written.
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `format-back-${n++}`);
    try {
      const rendered = back.renderHtml({ full: false });
      assert.match(rendered, /<span style="[^"]*font-weight:bold[^"]*">굵게<\/span>/);
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
});

test('an untouched document takes no new shapes at all', async () => {
  const doc = await open(body(textPara('하나'), textPara('둘')));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html, { measurement: measured(html), lineLayout: 'none' });
    assert.equal(out.applied.formatted, 0);
    const header = await part(out.bytes, 'Contents/header.xml');
    assert.equal(charPrs(header).length, 2);
    assert.equal(paraPrs(header).length, 1);
  } finally {
    await doc.close();
  }
});

test('size, colour, letter spacing and a font the document did not have are carried, the font added to every language', async () => {
  const doc = await open(body(textPara('첫째'), textPara('둘째')));
  try {
    const html = doc.renderHtml({ full: false });
    const look = { font: '새 글꼴', size: 16, color: 'rgb(255, 0, 0)', spacing: -0.8, italic: true, underline: true };
    const measurement = measured(html, { 첫째: { runs: [{ start: 0, end: 2, ...look }] }, 둘째: { runs: [{ start: 0, end: 2, ...look }] } });
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    const header = await part(out.bytes, 'Contents/header.xml');
    const section = await part(out.bytes, 'Contents/section0.xml');
    // The same change twice is one shape.
    const [a] = runsOf(section, '첫째');
    const [b] = runsOf(section, '둘째');
    assert.equal(a.id, b.id);
    assert.equal(charPrs(header).length, 3);
    const shape = charPrs(header).find((c) => c.includes(`id="${a.id}"`));
    // 16px is 12pt; letter spacing is a percent of the size; the font is font 1 of every language list.
    assert.match(shape, /height="1200"/);
    assert.match(shape, /textColor="#FF0000"/);
    assert.match(shape, /<hh:spacing hangul="-5" latin="-5"/);
    assert.match(shape, /<hh:fontRef hangul="1" latin="1"/);
    assert.match(shape, /<hh:italic\/>/);
    assert.match(shape, /<hh:underline type="BOTTOM" shape="SOLID" color="#FF0000"\/>/);
    for (const lang of ['HANGUL', 'LATIN']) assert.match(header, new RegExp(`<hh:fontface lang="${lang}" fontCnt="2">.*?<hh:font id="1" face="새 글꼴"`));
  } finally {
    await doc.close();
  }
});

test("a paragraph's alignment, margins and line spacing are carried, both of 한글's margin branches kept in step", async () => {
  const doc = await open(body(textPara('가운데'), textPara('그대로')), switchHeader());
  try {
    const html = doc.renderHtml({ full: false });
    // 160% in the header; the edit centres one paragraph, indents it 10px, hangs it 20px and gives it 200%.
    const measurement = measured(html, {
      가운데: { runs: [{ start: 0, end: 3, lineHeight: 80 / 3 }], para: { align: 'center', marginLeft: 10, paddingLeft: 20, indent: -20, marginTop: 4 } },
      그대로: { runs: [{ start: 0, end: 3, lineHeight: 64 / 3 }] }
    }, 1.6);
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    const header = await part(out.bytes, 'Contents/header.xml');
    const section = await part(out.bytes, 'Contents/section0.xml');
    const paraOf = (text) => /paraPrIDRef="(\d+)"/.exec(section.slice(section.lastIndexOf('<hp:p ', section.indexOf(text))))[1];
    assert.equal(paraOf('그대로'), '0', 'a paragraph the edit left alone keeps its shape');
    const id = paraOf('가운데');
    assert.notEqual(id, '0');
    const shape = paraPrs(header).find((p) => p.includes(`<hh:paraPr id="${id}"`));
    assert.match(shape, /<hh:align horizontal="CENTER"/);
    const [caseBranch, defaultBranch] = shape.split('<hp:default>');
    // The first line starts at 10px (750), the rest 20px further in: a hanging indent of -1500 from 750.
    assert.match(caseBranch, /<hc:intent value="-1500" unit="HWPUNIT"\/><hc:left value="750" unit="HWPUNIT"\/>/);
    assert.match(caseBranch, /<hc:prev value="300" unit="HWPUNIT"\/>/);
    assert.match(defaultBranch, /<hc:intent value="-3000" unit="HWPUNIT"\/><hc:left value="1500" unit="HWPUNIT"\/>/);
    assert.match(defaultBranch, /<hc:prev value="600" unit="HWPUNIT"\/>/);
    for (const branch of [caseBranch, defaultBranch]) assert.match(branch, /<hh:lineSpacing type="PERCENT" value="200"/);
    assert.match(header, /<hh:paraProperties itemCnt="2">/);
  } finally {
    await doc.close();
  }
});

test('an empty paragraph the edit sized takes that size, the only thing it has to show', async () => {
  const empty = '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"/></hp:p>';
  const doc = await open(body(textPara('위'), empty));
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html);
    measurement.blocks[measurement.blocks.length - 1].style.para.fontSize = 24;
    measurement.blocks[measurement.blocks.length - 1].style.para.lineHeight = 24;
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    const header = await part(out.bytes, 'Contents/header.xml');
    const section = await part(out.bytes, 'Contents/section0.xml');
    const id = /<hp:run charPrIDRef="(\d+)"\/><\/hp:p><\/hs:sec>/.exec(section)?.[1];
    assert.ok(id && id !== '0', 'the empty paragraph took a shape of its own');
    assert.match(charPrs(header).find((c) => c.includes(`id="${id}"`)), /height="1800"/);
  } finally {
    await doc.close();
  }
});

test('a paragraph whose measured text differs from its own keeps its runs as they are', async () => {
  const doc = await open(body(textPara('원래 글')));
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html, { '원래 글': { runs: [{ start: 0, end: 4, bold: true }] } });
    measurement.blocks.at(-1).style.runs = [{ ...PLAIN, start: 0, end: 2, bold: true }];
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.deepEqual(runsOf(section, '원래 글').map((r) => r.id), ['0']);
  } finally {
    await doc.close();
  }
});

// ── Rows ──

const cell = (w, text) => ({ bf: 2, w, h: 1500, para: textPara(text, w) });
const listTable = () =>
  tableXml({
    rows: [
      [cell(20000, '항목'), cell(20000, '금액')],
      [cell(20000, '여비'), cell(20000, '1,000')],
      [cell(20000, '숙박'), cell(20000, '2,000')]
    ]
  });
const rowHtml = (a, b) => `<tr><td><p>${a}</p></td><td><p>${b}</p></td></tr>`;

test('a row added to a table is made from a row of the same cells, and the grid is renumbered', async () => {
  const doc = await open(sectionXml(listTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const last = html.lastIndexOf('</tr>') + 5;
    const out = await doc.applyHtml(html.slice(0, last) + rowHtml('식비', '3,000') + html.slice(last), { lineLayout: 'none' });
    assert.equal(out.applied.rowsAdded, 1);
    assert.deepEqual(out.gaps, []);
    const section = await part(out.bytes, 'Contents/section0.xml');
    // A reader refuses a table whose rowCnt is not its number of rows.
    assert.match(section, /<hp:tbl [^>]*rowCnt="4"/);
    assert.equal((section.match(/<hp:tr>/g) ?? []).length, 4);
    assert.match(section, /<hp:cellAddr colAddr="0" rowAddr="3"\/>/);
    assert.match(section, /<hp:cellAddr colAddr="1" rowAddr="3"\/>/);
    assert.match(section, /<hp:sz width="40000" widthRelTo="ABSOLUTE" height="6000"/);
    const added = section.slice(section.indexOf('식비') - 600, section.indexOf('3,000'));
    assert.ok(!added.includes('숙박'), 'the copied row kept the text of the row it was made from');
    assert.ok(section.includes('2,000'));
  } finally {
    await doc.close();
  }
});

test('a row removed from a table leaves it, and the rows after it move up', async () => {
  const doc = await open(sectionXml(listTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const rows = [...html.matchAll(/<tr>[\s\S]*?<\/tr>/g)].map((m) => m[0]);
    const out = await doc.applyHtml(html.replace(rows[1], ''), { lineLayout: 'none' });
    assert.equal(out.applied.rowsRemoved, 1);
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /<hp:tbl [^>]*rowCnt="2"/);
    assert.ok(!section.includes('여비'));
    assert.match(section, /<hp:cellAddr colAddr="0" rowAddr="1"\/>/);
    assert.ok(!section.includes('rowAddr="2"'));
    assert.match(section, /<hp:sz width="40000" widthRelTo="ABSOLUTE" height="3000"/);
  } finally {
    await doc.close();
  }
});

test('a row a merged cell runs through is not removed, and that is reported', async () => {
  const merged = listTable()
    .replace(/(<hp:cellAddr colAddr="0" rowAddr="1"\/>)<hp:cellSpan colSpan="1" rowSpan="1"\/>/, '$1<hp:cellSpan colSpan="1" rowSpan="2"/>')
    // The second row's first cell covers the third row's, which therefore has one cell.
    .replace(/<hp:tr><hp:tc [^>]*>(?:(?!<hp:tc ).)*?숙박[\s\S]*?<\/hp:tc>/, '<hp:tr>');
  const doc = await open(sectionXml(merged, { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const rows = [...html.matchAll(/<tr>[\s\S]*?<\/tr>/g)].map((m) => m[0]);
    assert.equal(rows.length, 3);
    const out = await doc.applyHtml(html.replace(rows[2], ''), { lineLayout: 'none' });
    assert.equal(out.applied.rowsRemoved, 0);
    assert.ok(out.gaps.some((g) => g.kind === 'structure' && /merged cell/.test(g.detail)), JSON.stringify(out.gaps));
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /<hp:tbl [^>]*rowCnt="3"/);
  } finally {
    await doc.close();
  }
});

test("a cell's height and padding changed in the edit are the cell's in the .hwpx; an unchanged one is left alone", async () => {
  const doc = await open(sectionXml(listTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    // The renderer writes each td's height and padding inline; the edit changes the second row's first cell.
    // Every td tag reads the same, so each is found by the text after it.
    const retag = (source, text, change) => {
      const at = source.lastIndexOf('<td ', source.indexOf(text));
      const end = source.indexOf('>', at) + 1;
      return source.slice(0, at) + change(source.slice(at, end)) + source.slice(end);
    };
    let edited = retag(html, '여비', (td) => td.replace(/height:[\d.]+mm/, 'height:12mm').replace(/padding:[^;]+;/, 'padding:1mm 2mm;'));
    edited = retag(edited, '1,000', (td) => td.replace(/height:[\d.]+mm/, 'height:auto'));
    const out = await doc.applyHtml(edited, { lineLayout: 'none' });
    assert.equal(out.applied.cellsResized, 1);
    const section = await part(out.bytes, 'Contents/section0.xml');
    const cells = [...section.matchAll(/<hp:tc [^>]*>[\s\S]*?<\/hp:tc>/g)].map((m) => m[0]);
    // 12mm is 3402 HWPUNIT; padding is top/bottom 1mm (283), left/right 2mm (567).
    assert.match(cells[2], /<hp:cellSz width="20000" height="3402"\/>/);
    assert.match(cells[2], /<hp:cellMargin left="567" right="567" top="283" bottom="283"\/>/);
    assert.match(cells[2], /hasMargin="1"/);
    // `auto` says no height to carry, so that cell keeps its own.
    assert.match(cells[3], /<hp:cellSz width="20000" height="1500"\/>/);
    assert.match(cells[0], /<hp:cellSz width="20000" height="1500"\/>/);
  } finally {
    await doc.close();
  }
});

// ── Page breaks ──

test('a page break the edit put before a paragraph, or a wrapper it opens, is the paragraph\'s; one it took away is gone', async () => {
  const broken = textPara('셋째').replace('pageBreak="0"', 'pageBreak="1"');
  const doc = await open(body(textPara('첫째'), textPara('둘째'), broken, textPara('넷째')));
  try {
    const html = doc.renderHtml({ full: false });
    // The renderer marks the original's own break with a marker element; the edit drops it and adds two of its own.
    assert.match(html, /hwp-pagebreak/);
    const p = (text) => html.slice(html.lastIndexOf('<p ', html.indexOf(text)), html.indexOf('</p>', html.indexOf(text)) + 4);
    const edited = html
      .replace(/<div class="hwp-pagebreak"[^>]*><\/div>/, '')
      .replace(p('둘째'), p('둘째').replace('<p style="', '<p style="break-before:page;'))
      .replace(p('넷째'), `<section style="page-break-before:always">${p('넷째')}</section>`);
    const out = await doc.applyHtml(edited, { lineLayout: 'none' });
    assert.equal(out.applied.pageBreaks, 3);
    const section = await part(out.bytes, 'Contents/section0.xml');
    const breakOf = (text) => /pageBreak="(\d)"/.exec(section.slice(section.lastIndexOf('<hp:p ', section.indexOf(text))))[1];
    assert.deepEqual(['첫째', '둘째', '셋째', '넷째'].map(breakOf), ['0', '1', '0', '1']);
  } finally {
    await doc.close();
  }
});

// ── Tables and pictures ──

test('a table the edit added is made from a table of the same grid, as an object of its own', async () => {
  const doc = await open(sectionXml(listTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const table = html.slice(html.indexOf('<table'), html.indexOf('</table>') + 8);
    const copy = table.replace('여비', '교통비').replace('1,000', '9,000');
    const out = await doc.applyHtml(html.replace(table, `${table}${copy}`), { lineLayout: 'none' });
    assert.equal(out.applied.tablesAdded, 1);
    assert.deepEqual(out.gaps, []);
    const section = await part(out.bytes, 'Contents/section0.xml');
    const tables = [...section.matchAll(/<hp:tbl id="(\d+)"[^>]*rowCnt="(\d+)"/g)];
    assert.equal(tables.length, 2);
    assert.notEqual(tables[0][1], tables[1][1], 'two objects with one id');
    assert.ok(section.indexOf('교통비') > section.indexOf('여비'));
    assert.ok(section.includes('9,000') && section.includes('1,000'));
  } finally {
    await doc.close();
  }
});

/** A 1x1 PNG. */
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==';

test('a picture standing between paragraphs at a width in percent goes in at the size it was drawn', async () => {
  const doc = await open(body(textPara('그림 위')));
  try {
    const html = doc.renderHtml({ full: false });
    const edited = `${html}<img src="${PNG}" style="display:block;width:100%;max-height:230mm"/>`;
    // Without a measurement there is no size to give it, and that is said rather than the picture dropped.
    const blind = await doc.applyHtml(edited, { lineLayout: 'none' });
    assert.ok(blind.gaps.some((g) => g.kind === 'image'), JSON.stringify(blind.gaps));
  } finally {
    await doc.close();
  }
  const again = await open(body(textPara('그림 위')));
  try {
    const html = again.renderHtml({ full: false });
    const edited = `${html}<img src="${PNG}" style="display:block;width:100%;max-height:230mm"/>`;
    const measurement = measured(html);
    measurement.blocks.push({ text: '', width: 600, lines: [{ start: 0, top: 0, left: 0, width: 0, height: 20, baseline: 16, textHeight: 20 }], style: { runs: [], para: PARA } });
    measurement.images = [{ width: 400, height: 200 }];
    const out = await again.applyHtml(edited, { measurement, lineLayout: 'none' });
    assert.equal(out.applied.pictures, 1, JSON.stringify(out.gaps));
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /<hp:sz width="30000" widthRelTo="ABSOLUTE" height="15000"/);
  } finally {
    await again.close();
  }
});

test('text beside a table in one paragraph is changed in its own runs', async () => {
  const inline = sectionXml(tableXml({ rows: [[cell(20000, '칸')]] }), { height: 3000 }).replace('<hp:t/></hp:run>', '<hp:t>표 뒤 글</hp:t></hp:run>');
  const doc = await open(inline);
  try {
    const html = doc.renderHtml({ full: false });
    assert.ok(html.includes('표 뒤 글'));
    const out = await doc.applyHtml(html.replace('표 뒤 글', '표 뒤 새 글'), { lineLayout: 'none' });
    assert.equal(out.applied.changed, 1);
    assert.deepEqual(out.gaps, []);
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.ok(section.indexOf('표 뒤 새 글') > section.indexOf('</hp:tbl>'), 'the text moved to the other side of the table');
  } finally {
    await doc.close();
  }
});

// ── Tables too long for their page ──

/** A paragraph holding only `table`, laid out as a character, in paragraph shape `paraPr`. */
const tablePara = (table, paraPr = 0) =>
  `<hp:p id="0" paraPrIDRef="${paraPr}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">${table}<hp:t/></hp:run>` +
  `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="9000" textheight="9000" baseline="7650" spacing="0" horzpos="0" horzsize="40000" flags="393216"/></hp:linesegarray></hp:p>`;
const rowsTable = (n, pageBreak = 'CELL') =>
  tableXml({ rows: Array.from({ length: n }, (_, i) => [cell(20000, `행${i + 1}`), cell(20000, `값${i + 1}`)]) }).replace('pageBreak="CELL"', `pageBreak="${pageBreak}"`);
/** A centred paragraph shape next to the fixture's left one. */
const centredHeader = () =>
  plainHeader().replace('<hh:paraProperties itemCnt="1">', '<hh:paraProperties itemCnt="2">').replace(
    '</hh:paraPr></hh:paraProperties>',
    '</hh:paraPr><hh:paraPr id="1" tabPrIDRef="0" condense="0"><hh:align horizontal="CENTER" vertical="BASELINE"/>' +
      '<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>' +
      '<hh:lineSpacing type="PERCENT" value="100" unit="HWPUNIT"/></hh:paraPr></hh:paraProperties>'
  );

test('the flow is paginated as print does it: a table that runs past the end of its page is found, one that fits is not', async () => {
  const { tablesPastThePage } = await import('../dist/hwpx/table-flow.js');
  const para = (top, height = 20, breakBefore = false) => ({ kind: 'para', text: 'x', images: 0, breakBefore, measured: { text: 'x', width: 600, lines: [{ start: 0, top, left: 0, width: 10, height, baseline: 16, textHeight: 20 }] } });
  const table = (top, height, breakBefore = false) => ({ kind: 'table', rows: [], caption: null, breakBefore, box: { top, height } });
  const fits = table(20, 500);
  const crosses = table(540, 200);
  const afterBreak = table(900, 900, true);
  const later = table(1900, 100);
  const blocks = [para(0), fits, para(520), crosses, para(740), afterBreak, para(1800), later];
  const past = tablesPastThePage(blocks, 1000);
  // 540 + 200 fits a 1000px page; after the forced break at 900, 900 tall fits a page of its own; the table at
  // 1900 sits on the page that starts at 1900 and fits.
  assert.deepEqual([...past], []);
  const tight = tablesPastThePage(blocks, 700);
  assert.ok(tight.has(crosses), 'a table running past the end of a 700px page');
  assert.ok(tight.has(afterBreak), 'a table taller than a page is always past it');
  assert.ok(!tight.has(fits));
});

test('a table the edit made too long for its page is released from its line, as 한글 does it; one that fits or never breaks is left alone', async () => {
  const doc = await open(
    body(textPara('머리'), tablePara(rowsTable(2)), tablePara(rowsTable(5, 'NONE')), tablePara(rowsTable(6), 1), tablePara(rowsTable(8, 'TABLE'))),
    centredHeader()
  );
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html);
    // As a browser laid it out: the first table fits the first page, the others run past their pages' ends.
    measurement.tables = [
      { top: 40, height: 100 },
      { top: 900, height: 300 },
      { top: 1220, height: 1000 },
      { top: 2300, height: 900 }
    ];
    const pageHeight = ((84188 - 5669 - 5669) / 7200) * 96;
    assert.ok(pageHeight > 900 && pageHeight < 1000);
    // Measured line layout on, so the paragraphs do get one written.
    const out = await doc.applyHtml(html, { measurement });
    assert.equal(out.applied.tablesReleased, 2);
    const section = await part(out.bytes, 'Contents/section0.xml');
    const tables = [...section.matchAll(/<hp:tbl [^>]*>[\s\S]*?<hp:pos [^>]*\/>/g)].map((m) => m[0]);
    assert.equal(tables.length, 4);
    const posOf = (t) => Object.fromEntries([.../<hp:pos ([^>]*)\/>/.exec(t)[1].matchAll(/(\w+)="([^"]*)"/g)].map((a) => [a[1], a[2]]));
    // Left as the form had them: the table that fits, and the one set never to break.
    assert.equal(posOf(tables[0]).treatAsChar, '1');
    assert.equal(posOf(tables[1]).treatAsChar, '1');
    assert.match(tables[1], /pageBreak="NONE"/);
    for (const [t, side] of [[tables[2], 'CENTER'], [tables[3], 'LEFT']]) {
      const pos = posOf(t);
      assert.deepEqual(
        { treatAsChar: pos.treatAsChar, flowWithText: pos.flowWithText, vertRelTo: pos.vertRelTo, vertOffset: pos.vertOffset, horzRelTo: pos.horzRelTo, horzAlign: pos.horzAlign },
        { treatAsChar: '0', flowWithText: '1', vertRelTo: 'PARA', vertOffset: '0', horzRelTo: 'COLUMN', horzAlign: side }
      );
      assert.match(t, /textWrap="TOP_AND_BOTTOM"/);
      assert.match(t, /pageBreak="CELL"/);
    }
    // The released tables' paragraphs keep no line as tall as the table: a reader would reserve it twice.
    const hostOf = (t) => {
      const at = section.indexOf(t);
      const end = section.indexOf('</hp:tbl>', at);
      return section.slice(end, section.indexOf('</hp:p>', end));
    };
    assert.ok(section.includes('<hp:linesegarray>'), 'the measured layout was written for the text');
    for (const t of tables) assert.ok(!hostOf(t).includes('<hp:linesegarray>'), 'a table paragraph kept a line as tall as its table');
    // Their grids are what they were.
    assert.match(tables[3], /rowCnt="8"/);
  } finally {
    await doc.close();
  }
});

test('a table too long for its page that shares its line with text stays as it is, and that is reported', async () => {
  const doc = await open(body(textPara('머리'), tablePara(rowsTable(6)).replace('<hp:t/></hp:run>', '<hp:t>표 뒤 글</hp:t></hp:run>')));
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html);
    measurement.tables = [{ top: 900, height: 600 }];
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    assert.equal(out.applied.tablesReleased, 0);
    assert.ok(out.gaps.some((g) => /shares its line with text/.test(g.detail)), JSON.stringify(out.gaps));
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.equal((section.match(/treatAsChar="1"/g) ?? []).length, 1);
  } finally {
    await doc.close();
  }
});

// ── Cell margins as 한글 applies them ──
// A cell uses its own margins (hp:cellMargin) only with hasMargin="1" (셀 속성 "안 여백 지정"); otherwise the
// table's (hp:inMargin). The renderers showed the cell's own regardless, so a form whose table margin differs from
// its cells' showed other margins in HTML than in 한글, and a .hwpx written back kept 한글's.

/** listTable with the table's margin 1 mm (284) and every cell without margins of its own (hasMargin="0", 0.5 mm). */
const tableMarginTable = () =>
  listTable()
    .replace('<hp:inMargin left="0" right="0" top="0" bottom="0"/>', '<hp:inMargin left="284" right="284" top="284" bottom="284"/>')
    .replace(/hasMargin="1"/g, 'hasMargin="0"')
    .replace(/<hp:cellMargin left="0" right="0" top="0" bottom="0"\/>/g, '<hp:cellMargin left="141" right="141" top="141" bottom="141"/>');

test("a cell without margins of its own shows its table's margins, as 한글 does; one with its own shows those", async () => {
  const doc = await open(sectionXml(tableMarginTable(), { height: 5000 }));
  try {
    const pads = [...doc.renderHtml({ full: false }).matchAll(/padding:([\d.]+)mm/g)].map((m) => m[1]);
    assert.ok(pads.length >= 6);
    assert.ok(pads.every((p) => p === '1.00'), `table margin expected, got ${pads.join(',')}`);
  } finally {
    doc.close?.();
  }
  const own = await open(sectionXml(tableMarginTable().replace('hasMargin="0"', 'hasMargin="1"'), { height: 5000 }));
  try {
    const pads = [...own.renderHtml({ full: false }).matchAll(/padding:([\d.]+)mm/g)].map((m) => m[1]);
    assert.equal(pads[0], '0.50', 'the first cell has its own 0.5 mm');
    assert.ok(pads.slice(1).every((p) => p === '1.00'));
  } finally {
    own.close?.();
  }
});

test("a padding that differs from the table's margin becomes the cell's own in the .hwpx; the table's margin stays", async () => {
  const doc = await open(sectionXml(tableMarginTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    // An HTML made when the renderer showed the cells' own 0.5 mm: every td says 0.5 mm, while 한글 applies 1 mm.
    const edited = html.replace(/padding:[\d.]+mm[^;"]*/g, 'padding:0.50mm 0.50mm 0.50mm 0.50mm');
    const out = await doc.applyHtml(edited, { lineLayout: 'none' });
    const section = await part(out.bytes, 'Contents/section0.xml');
    const cells = [...section.matchAll(/<hp:tc [^>]*>[\s\S]*?<\/hp:tc>/g)].map((m) => m[0]);
    assert.equal(cells.length, 6);
    for (const c of cells) {
      assert.match(c, /hasMargin="1"/);
      assert.match(c, /<hp:cellMargin left="141" right="141" top="141" bottom="141"\/>/);
    }
    assert.match(section, /<hp:inMargin left="284" right="284" top="284" bottom="284"\/>/);
  } finally {
    doc.close?.();
  }
  // The HTML that says the table's own 1 mm is no change: the cells keep using the table's margin.
  const fresh = await open(sectionXml(tableMarginTable(), { height: 5000 }));
  try {
    const same = await fresh.applyHtml(fresh.renderHtml({ full: false }), { lineLayout: 'none' });
    const kept = await part(same.bytes, 'Contents/section0.xml');
    assert.equal((kept.match(/hasMargin="1"/g) ?? []).length, 0);
  } finally {
    fresh.close?.();
  }
});

// ── Characters 한글 cannot show ──
// A variation selector (✓ written as ✓︎ with U+FE0E, an emoji with U+FE0F) only picks a glyph's look in a browser;
// 한글 draws it as a box of its own after the mark. It is no text: neither written nor counted.
test('a variation selector after a mark is left out of the .hwpx text, so 한글 shows no box after it', async () => {
  const doc = await open(body(textPara('과정( )')));
  try {
    const edited = doc.renderHtml({ full: false }).replace('과정( )', '과정(✓︎) 완료️');
    const out = await doc.applyHtml(edited, { lineLayout: 'none' });
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /과정\(✓\) 완료</);
    assert.ok(!/[︀-️]/.test(section), 'a variation selector reached the .hwpx');
  } finally {
    await doc.close();
  }
});

// ── Line metrics as 한글 stores them ──
// Measured on the line layouts of real 한글 files: the text height and the line height are the character size, the
// baseline 85% of it, and the spacing below the line the size times the line spacing's excess (10pt at 160%:
// 1000, 1000, 850, 600; the next line 1600 below). A browser's glyph box is taller and has no spacing, so lines
// written from it left each paragraph short of what 한글 makes of it.
test("an edited paragraph's lines carry 한글's own line metrics; a line holding an object keeps its height", async () => {
  const { hangulLineMetrics } = await import('../dist/hwpx/line-layout.js');
  assert.deepEqual(hangulLineMetrics(1000, 1.6), { vertsize: 1000, textheight: 1000, baseline: 850, spacing: 600 });
  assert.deepEqual(hangulLineMetrics(800, 1.3), { vertsize: 800, textheight: 800, baseline: 680, spacing: 240 });
  assert.deepEqual(hangulLineMetrics(1100, 1.0), { vertsize: 1100, textheight: 1100, baseline: 935, spacing: 0 });

  const doc = await open(body(textPara('바뀌기 전')));
  try {
    const edited = doc.renderHtml({ full: false }).replace('바뀌기 전', '첫째 줄 둘째 줄');
    // Two lines of 10pt (40/3 px) at 160%: the browser's glyph boxes are 15.6px tall, 21.33px apart.
    const size = 40 / 3;
    const measurement = {
      contentHeight: 40,
      blocks: [{
        text: '첫째 줄 둘째 줄',
        width: 600,
        lines: [
          { start: 0, top: 2.87, left: 0, width: 50, height: 15.6, baseline: 12, textHeight: 15.6 },
          { start: 5, top: 24.2, left: 0, width: 50, height: 15.6, baseline: 12, textHeight: 15.6 }
        ],
        style: { runs: [{ ...PLAIN, start: 0, end: 9, size, lineHeight: size * 1.6 }], para: { ...PARA, lineHeight: 16 * 1.6 } }
      }]
    };
    const out = await doc.applyHtml(edited, { measurement });
    const section = await part(out.bytes, 'Contents/section0.xml');
    const segs = [...section.matchAll(/<hp:lineseg ([^>]*)\/>/g)].map((m) => Object.fromEntries([...m[1].matchAll(/(\w+)="(-?\d+)"/g)].map((a) => [a[1], Number(a[2])])));
    const written = segs.filter((g) => g.textpos === 0 || g.textpos === 5).slice(-2);
    assert.equal(written.length, 2);
    for (const g of written) assert.deepEqual([g.vertsize, g.textheight, g.baseline, g.spacing], [1000, 1000, 850, 600]);
    // The first line at the top of its line box (the glyph box less half the leading), the next one 1600 below.
    assert.equal(written[0].vertpos, 0);
    assert.equal(written[1].vertpos - written[0].vertpos, 1600);
  } finally {
    await doc.close();
  }
});

// ── Line boxes as 한글 makes them ──
// A browser line is never less than its paragraph's own size times the line height, and a <p> with no size takes the
// page's 16px: every line of smaller text was taller than in 한글 (measured on 한글's own files: 8pt at 130% in a cell
// came out 595 HWPUNIT taller a line). The paragraph takes the smallest size its text has.
test("a paragraph takes its text's smallest size, so the browser's lines are as tall as 한글's", async () => {
  const doc = await open(body(textPara('작은 글씨')));
  try {
    const html = doc.renderHtml({ full: false });
    const p = /<p style="([^"]*)">((?:(?!<\/p>)[\s\S])*작은 글씨[\s\S]*?)<\/p>/.exec(html);
    assert.ok(p, 'the paragraph is rendered');
    const span = /font-size:([0-9.]+mm)/.exec(p[2])[1];
    assert.match(p[1], new RegExp(`^font-size:${span.replace('.', '\\.')};`));
    // The renderer's own output needs nothing more.
    const { withHangulLineBoxes } = await import('../dist/index.js');
    assert.equal(withHangulLineBoxes(html).changed, 0);
  } finally {
    await doc.close();
  }
});

test('HTML rendered before that gets the size added, and only where its text is all in sized spans', async () => {
  const { withHangulLineBoxes } = await import('../dist/index.js');
  const old = '<p style="margin:0;line-height:1.30"><span class="hwp-bullet">-&nbsp;</span><span style="font-size:3.88mm;font-family:a">큰</span><span style="font-size:8pt">작은</span><br/></p>';
  const fixed = withHangulLineBoxes(old);
  assert.equal(fixed.changed, 1);
  assert.match(fixed.html, /^<p style="font-size:2\.82mm;margin:0;line-height:1\.30">/);
  assert.ok(fixed.html.endsWith('<span style="font-size:8pt">작은</span><br/></p>'), 'the text is untouched');
  // Text of the paragraph's own, a size already stated, no line height, no sized text: left as they are.
  for (const html of [
    '<p style="margin:0;line-height:1.30">맨 글자<span style="font-size:3mm">a</span></p>',
    '<p style="font-size:4mm;line-height:1.30"><span style="font-size:3mm">a</span></p>',
    '<p style="margin:0"><span style="font-size:3mm">a</span></p>',
    '<p style="line-height:1.6"><span style="font-size:3mm"><b>a</b></span></p>',
    '<p style="line-height:1.6">&#8203;</p>'
  ]) assert.deepEqual(withHangulLineBoxes(html), { html, changed: 0 }, html);
});

// ── Paragraph spacing as 한글 adds it ──
// Measured on 한글's own files: the space between two paragraphs is the first one's spacing below plus the next one's
// spacing above (300 + 200 = 500 HWPUNIT). A browser collapses two margins into the larger (300), so the spacing is
// padding, which never collapses.
test("a paragraph's spacing is padding, so a browser adds the two around a break as 한글 does", async () => {
  const doc = await open(body(textPara('위'), textPara('아래')), switchHeader());
  try {
    // The edit gives the second paragraph 4px (300 HWPUNIT, 1.06mm) above and the first 3px (225, 0.79mm) below.
    const html = doc.renderHtml({ full: false });
    const measurement = measured(html, { 위: { para: { marginBottom: 3 } }, 아래: { para: { marginTop: 4 } } });
    const out = await doc.applyHtml(html, { measurement, lineLayout: 'none' });
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `format-back-${n++}`);
    try {
      const rendered = back.renderHtml({ full: false });
      const styleOf = (text) => /<p style="([^"]*)">(?:(?!<\/p>)[\s\S])*?<\/p>/g.exec(rendered.slice(rendered.lastIndexOf('<p ', rendered.indexOf(text))))[1];
      assert.match(styleOf('위'), /(?:^|;)padding-bottom:0\.79mm/);
      assert.match(styleOf('아래'), /(?:^|;)padding-top:1\.06mm/);
      for (const m of rendered.matchAll(/<p style="([^"]*)"/g)) assert.ok(!/(?:^|;)margin-(?:top|bottom):/.test(m[1]), `no vertical margin: ${m[1]}`);
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
  const { withHangulLineBoxes } = await import('../dist/index.js');
  const old = '<p style="margin:0;margin-top:1.06mm;margin-bottom:0.71mm;line-height:1.60">맨 글자</p>';
  assert.equal(withHangulLineBoxes(old).html, '<p style="margin:0;padding-top:1.06mm;padding-bottom:0.71mm;line-height:1.60">맨 글자</p>');
  // A paragraph that shows a box of its own keeps its margins: padding would grow the box.
  for (const html of [
    '<p style="margin-top:2mm;background:#eee">a</p>',
    '<p style="margin-top:2mm;border-top:1px solid">a</p>',
    '<p style="margin-top:2mm;padding-top:1mm">a</p>'
  ]) assert.deepEqual(withHangulLineBoxes(html), { html, changed: 0 }, html);
});

// ── Line breaks where 한글 reads them ──
// 한글 writes a line break inside the <hp:t> it breaks (mixed content) and ignores one standing beside it in the run:
// written that way, a reference list typed one entry per line ran on as one line in 한글.
test('a line break in the edit is written inside its <hp:t>, as 한글 writes and reads it', async () => {
  const doc = await open(body(textPara('참고문헌')));
  try {
    const edited = doc.renderHtml({ full: false }).replace('참고문헌', '참고문헌<br/>[1] 첫째<br/>[2] 둘째');
    const out = await doc.applyHtml(edited, { lineLayout: 'none' });
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /<hp:t>참고문헌<hp:lineBreak\/>\[1\] 첫째<hp:lineBreak\/>\[2\] 둘째<\/hp:t>/);
    assert.ok(!/<\/hp:t>\s*<hp:lineBreak\/>|<hp:run[^>]*>\s*<hp:lineBreak\/>/.test(section), 'no line break outside an <hp:t>');
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `format-back-${n++}`);
    try {
      assert.match(back.renderHtml({ full: false }), /참고문헌<\/span><br\/><span[^>]*>\[1\] 첫째<\/span><br\/><span[^>]*>\[2\] 둘째/);
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
});

test("a line break 한글 wrote inside an <hp:t> is shown, and an edit elsewhere keeps it", async () => {
  const doc = await open(body(textPara('위줄아래줄'), textPara('다른 문단')).replace('위줄아래줄', '위줄<hp:lineBreak/>아래줄'));
  try {
    const html = doc.renderHtml({ full: false });
    assert.match(html, /위줄<\/span><br\/><span[^>]*>아래줄/);
    const out = await doc.applyHtml(html.replace('다른 문단', '바뀐 문단'), { lineLayout: 'none' });
    const section = await part(out.bytes, 'Contents/section0.xml');
    assert.match(section, /<hp:t>위줄<hp:lineBreak\/>아래줄<\/hp:t>/);
    assert.match(section, /바뀐 문단/);
  } finally {
    await doc.close();
  }
});

// HTML rendered before in-text breaks were read has none of them: a paragraph that differs from its original only by
// those breaks is the original, and keeps them. HTML that carries the mark had them, so a removed one was an edit.
test("HTML rendered before in-text breaks were read keeps 한글's breaks; a break removed from marked HTML is removed", async () => {
  const xml = body(textPara('위줄아래줄'), textPara('다른 문단')).replace('위줄아래줄', '위줄<hp:lineBreak/>아래줄');
  const doc = await open(xml);
  try {
    const full = doc.renderHtml();
    assert.ok(full.includes('<meta name="hwp-line-breaks" content="in-text">'), 'the renderer marks its HTML');
    const unbroken = (html) => html.replace(/위줄<\/span><br\/><span[^>]*>아래줄/, (m) => m.replace(/<\/span><br\/><span[^>]*>/, ''));
    // As an older rendering had it: no break, no mark; another paragraph edited.
    const legacy = unbroken(full).replace('<meta name="hwp-line-breaks" content="in-text">', '').replace('다른 문단', '바뀐 문단');
    assert.ok(!/위줄<\/span><br\/>/.test(legacy));
    const kept = await part((await doc.applyHtml(legacy, { lineLayout: 'none' })).bytes, 'Contents/section0.xml');
    assert.match(kept, /<hp:t>위줄<hp:lineBreak\/>아래줄<\/hp:t>/);
    assert.match(kept, /바뀐 문단/);
  } finally {
    await doc.close();
  }
  const again = await open(xml);
  try {
    const removed = await part((await again.applyHtml(again.renderHtml().replace(/위줄<\/span><br\/><span[^>]*>아래줄/, (m) => m.replace(/<\/span><br\/><span[^>]*>/, '')), { lineLayout: 'none' })).bytes, 'Contents/section0.xml');
    assert.match(removed, /위줄아래줄/);
    assert.ok(!removed.includes('<hp:lineBreak/>'));
  } finally {
    await again.close();
  }
});

// A paragraph's last line break opens an empty line in 한글; a browser drops a <br> that ends its block. The renderer
// keeps the line with a zero-width space, which is no text: the paragraph reads the same and writes back unchanged.
test("a paragraph's last line break keeps its empty line in the HTML, and the document writes back unchanged", async () => {
  const doc = await open(body(textPara('끝줄바꿈'), textPara('다음')).replace('끝줄바꿈', '끝줄바꿈<hp:lineBreak/>'));
  try {
    const html = doc.renderHtml({ full: false });
    assert.match(html, /끝줄바꿈<\/span><br\/>&#8203;<\/p>/);
    const out = await doc.applyHtml(html, { lineLayout: 'none' });
    assert.equal(out.applied.changed, 0);
    assert.match(await part(out.bytes, 'Contents/section0.xml'), /<hp:t>끝줄바꿈<hp:lineBreak\/><\/hp:t>/);
  } finally {
    await doc.close();
  }
});

// ── Cell borders that take no room ──
// 한글 sets a cell's text in its width less its margins; a browser took the collapsed border out of it too (about 2px,
// at least one device pixel per line), so text broke earlier. The borders are drawn over the cells instead, each
// line once: two copies rounded to different pixels look like a double-weight line.
test('cell borders are drawn over the cells, each line once, a shared edge the heavier of the two', async () => {
  const { withHangulCellBorders } = await import('../dist/index.js');
  const b = (w) => `${w}mm solid #000000`;
  // A 2x2 grid whose first column is one cell two rows tall, and a nested table in the last cell.
  const html =
    '<html><head></head><body><table>' +
    `<tr><td rowspan="2" style="padding:1mm;border-top:${b(0.12)};border-right:${b(0.12)};border-bottom:${b(0.4)};border-left:${b(0.12)}">a</td>` +
    `<td style="border-top:${b(0.12)};border-right:${b(0.12)};border-bottom:none;border-left:${b(0.12)}">b</td></tr>` +
    `<tr><td style="border-top:${b(0.7)};border-right:${b(0.12)};border-bottom:${b(0.12)};border-left:none">` +
    `<table><tr><td style="border-top:${b(0.12)};border-right:${b(0.12)};border-bottom:${b(0.12)};border-left:${b(0.12)}">n</td></tr></table></td></tr>` +
    '</table></body></html>';
  const out = withHangulCellBorders(html);
  assert.equal(out.changed, 4);
  const styleOf = (text) => /style="([^"]*)"/.exec(out.html.slice(out.html.lastIndexOf('<td', out.html.indexOf(`>${text}<`))))[1];
  const vars = (text) => Object.fromEntries([...styleOf(text).matchAll(/--hwp-b([trbl]):([^;]+)/g)].map((m) => [m[1], m[2]]));
  // a: top and left on the table's edge, bottom on it too (two rows tall), not its right (b and the cell below draw that).
  assert.deepEqual(vars('a'), { t: b(0.12), l: b(0.12), b: b(0.4) });
  assert.match(styleOf('a'), /^padding:1mm;border-top:/, 'its own borders stay in its style');
  // b: top edge and right edge; its left is shared with a, the same weight.
  assert.deepEqual(vars('b'), { t: b(0.12), l: b(0.12), r: b(0.12) });
  // The cell under b: its top takes its own 0.7mm over b's none, its left is a's right (its own is none), and it is
  // on the table's bottom and right edges.
  const lower = /<td style="([^"]*)"><table>/.exec(out.html)[1];
  assert.match(lower, /--hwp-bt:0\.7mm solid #000000/);
  assert.match(lower, /--hwp-bl:0\.12mm solid #000000/);
  assert.match(lower, /--hwp-bb:0\.12mm solid #000000/);
  assert.match(lower, /--hwp-br:0\.12mm solid #000000/);
  // The nested table is a grid of its own: its one cell draws all four.
  assert.deepEqual(Object.keys(vars('n')).sort(), ['b', 'l', 'r', 't']);
  // The stylesheet takes the cells' own borders off and draws these; a second pass changes nothing.
  assert.match(out.html, /<style id="hwp-cell-borders">\[style\*="--hwp-cell"\]\{position:relative;border-style:none!important\}/);
  assert.deepEqual(withHangulCellBorders(out.html), { html: out.html, changed: 0 });
});

// 한글's double border (0.5mm, 0.7mm in real forms) is under the 3px a browser needs to draw two lines, so the HTML
// showed one thick line. Drawn over the cells it takes no room, so it is drawn at 한글's span, never under 3px.
test("a double border is drawn as two lines, at 한글's span and never under 3px", async () => {
  const { withHangulCellBorders } = await import('../dist/index.js');
  const html = '<table><tr><td style="border-top:0.5mm double #000000;border-left:0.12mm solid #000000;border-bottom:0.12mm solid #000000;border-right:0.12mm solid #000000">a</td></tr></table>';
  const style = /style="([^"]*)"/.exec(withHangulCellBorders(html).html.slice(withHangulCellBorders(html).html.indexOf('<td')))[1];
  assert.match(style, /--hwp-bt:max\(0\.83mm,3px\) double #000000;--hwp-btw:max\(0\.83mm,3px\)/);
  assert.match(style, /--hwp-bl:0\.12mm solid #000000;--hwp-blw:0\.12mm/);
});

// A table the edit added whose grid the original has no table of was left out of the .hwpx (a 4-row table under a
// form's 2-column ones). It is built cell by cell in the look of the original's nearest table.
test('a table the edit added in a grid the original does not have is built, its cells, spans and widths as stated', async () => {
  const doc = await open(sectionXml(listTable(), { height: 5000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const added =
      '<table style="border-collapse:collapse"><colgroup><col style="width:20mm"/><col style="width:30mm"/><col style="width:40mm"/></colgroup>' +
      '<tr><td>구분</td><td>내용</td><td>비고</td></tr>' +
      '<tr><td rowspan="2">가</td><td>하나</td><td>A</td></tr>' +
      '<tr><td>둘</td><td>B</td></tr>' +
      '<tr><td>나</td><td colspan="2">셋 넷</td></tr></table>';
    const out = await doc.applyHtml(`${html}${added}`, { lineLayout: 'none' });
    assert.equal(out.applied.tablesAdded, 1);
    assert.ok(!out.gaps.some((g) => g.kind === 'table'), JSON.stringify(out.gaps));
    const section = await part(out.bytes, 'Contents/section0.xml');
    const built = section.slice(section.lastIndexOf('<hp:tbl ', section.indexOf('구분')), section.indexOf('</hp:tbl>', section.indexOf('셋 넷')));
    assert.match(built, /rowCnt="4"/);
    assert.match(built, /colCnt="3"/);
    for (const text of ['구분', '내용', '비고', '가', '하나', '둘', 'B', '셋 넷']) assert.ok(built.includes(`>${text}<`), text);
    // The merged cells and the stated widths (20/30/40 mm: 5669/8504/11339 HWPUNIT).
    assert.match(built, /<hp:cellAddr colAddr="0" rowAddr="1"\/><hp:cellSpan colSpan="1" rowSpan="2"\/>/);
    assert.match(built, /<hp:cellAddr colAddr="1" rowAddr="2"\/>/, 'the cell after a merged one sits in the next column');
    assert.match(built, /<hp:cellAddr colAddr="1" rowAddr="3"\/><hp:cellSpan colSpan="2" rowSpan="1"\/><hp:cellSz width="19843"/);
    // It opens again, and reads back as the edit wrote it.
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `format-back-${n++}`);
    try {
      const rendered = back.renderHtml({ full: false });
      assert.equal((rendered.match(/<table/g) ?? []).length, 2);
      assert.match(rendered, /rowspan="2"[^>]*>[\s\S]*?가/);
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
});

// A built table's cells were all copies of the model's first cell, a header cell, so every cell took its grey. Each
// cell is now a copy of one with the background the edit gives it.
test("a built table's cells take the background the edit gives each: the header grey only where stated", async () => {
  const header = headerXml([
    borderFill({ id: 1 }),
    borderFill({ id: 2, left: SOLID, right: SOLID, top: SOLID, bottom: SOLID }),
    borderFill({ id: 3, left: SOLID, right: SOLID, top: SOLID, bottom: SOLID, brush: '<hc:winBrush faceColor="#F2F2F2" hatchColor="#000000" alpha="0"/>' })
  ]);
  const grey = (w, text) => ({ ...cell(w, text), bf: 3 });
  const form = tableXml({ rows: [[grey(20000, '항목'), grey(20000, '금액')], [cell(20000, '여비'), cell(20000, '1,000')]] });
  const doc = await open(sectionXml(form, { height: 5000 }), header);
  try {
    const html = doc.renderHtml({ full: false });
    const added =
      '<table><tr><td style="background-color:#f2f2f2">구분</td><td style="background-color:#F2F2F2">내용</td><td style="background:rgb(242, 242, 242)">비고</td></tr>' +
      '<tr><td>가</td><td>하나</td><td>A</td></tr></table>';
    const out = await doc.applyHtml(`${html}${added}`, { lineLayout: 'none' });
    assert.equal(out.applied.tablesAdded, 1);
    const section = await part(out.bytes, 'Contents/section0.xml');
    const built = section.slice(section.lastIndexOf('<hp:tbl ', section.indexOf('구분')));
    const fills = [...built.matchAll(/<hp:tc [^>]*borderFillIDRef="(\d+)"/g)].map((m) => m[1]);
    assert.deepEqual(fills.slice(0, 6), ['3', '3', '3', '2', '2', '2'], 'grey where the edit says so, plain elsewhere');
  } finally {
    await doc.close();
  }
});
