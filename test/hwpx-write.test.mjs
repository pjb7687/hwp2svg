// Writing an edited HTML document back out as .hwpx (src/hwpx/html-apply.ts, line-layout.ts, package.ts).
// The fixtures are synthetic packages, so a merged-cell grid can be checked without a real document.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { borderFill, headerXml, tableXml, sectionXml, textPara, emptyPara, hwpxZip } from './hwpx-fixture.mjs';

const SOLID = ['SOLID', '0.12 mm', '#000000'];
const header = () => headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: SOLID, right: SOLID, top: SOLID, bottom: SOLID })]);

let n = 0;
async function open(section) {
  const { HwpxDocument } = await import('../dist/index.js');
  return HwpxDocument.open(await hwpxZip(header(), section), `write-${process.pid}-${n++}`);
}

/** A 2x3 grid whose first cell spans two columns, so a merge survives or does not. */
function mergedGrid() {
  const cell = (w, text, extra = {}) => ({ bf: 2, w, h: 1500, para: textPara(text, w), ...extra });
  return tableXml({
    rows: [
      [cell(20000, '구분', { colSpan: 2 }), cell(14000, '금액')],
      [cell(12000, '여비'), cell(8000, '숙박'), cell(14000, '1,000')]
    ],
    colCnt: 3
  });
}

/** The text of every block the renderer emits, in order, with the empty-paragraph filler removed. */
const blocks = (html) =>
  html
    .replace(/<style[\s\S]*?<\/style>/g, '')
    .replace(/<head[\s\S]*?<\/head>/g, '')
    .replace(/<[^>]+>/g, '\u0001')
    .split('\u0001')
    .map((s) => s.replace(/​|&#8203;/g, ''))
    .filter((s) => !/^\n*$/.test(s));

const entryNames = async (bytes) => Object.keys((await JSZip.loadAsync(bytes)).files).filter((name) => !name.endsWith('/'));

/**
 * A measurement that puts every block on one line, as a browser would for text that fits. One entry per block
 * element, empty paragraphs included, which is what MEASURE_SCRIPT returns.
 */
function oneLinePerBlock(html, width = 600) {
  const texts = [...html.matchAll(/<p\b[^>]*>([\s\S]*?)<\/p>/g)].map((m) => m[1].replace(/<[^>]+>/g, '').replace(/\u200b|&#8203;/g, ''));
  return {
    contentHeight: 20,
    blocks: texts.map((text) => ({ text, width, lines: [{ start: 0, top: 0, left: 0, width: Math.min(width, text.length * 8), height: 20, baseline: 16, textHeight: 20 }] }))
  };
}

test('an unedited document is written back with every word and the whole grid', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html);
    assert.deepEqual(out.gaps.filter((g) => g.kind !== 'layout'), []);
    assert.deepEqual({ ...out.applied, relaid: 0 }, { changed: 0, added: 0, removed: 0, tablesRemoved: 0, relaid: 0 });
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `reopen-${process.pid}-${n++}`);
    try {
      assert.deepEqual(blocks(back.renderHtml({ full: false })), blocks(html));
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
});

test('a merged cell keeps its span, its address and its width', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html.replace('1,000', '2,500'));
    assert.equal(out.applied.changed, 1);
    const zip = await JSZip.loadAsync(out.bytes);
    const section = await zip.file('Contents/section0.xml').async('text');
    // The grid is the original's, untouched: the row count a reader insists on, the spans and the addresses.
    assert.match(section, /<hp:tbl [^>]*rowCnt="2"[^>]*colCnt="3"/);
    assert.equal((section.match(/<hp:tr>/g) ?? []).length, 2);
    assert.match(section, /<hp:cellSpan colSpan="2" rowSpan="1"\/>/);
    assert.equal((section.match(/<hp:cellAddr /g) ?? []).length, 5);
    assert.match(section, /<hp:cellAddr colAddr="2" rowAddr="1"\/>/);
    assert.match(section, /<hp:cellSz width="20000" height="1500"\/>/);
    assert.match(section, /2,500/);
    // Every cell still carries the pieces a reader needs, or it crashes on the table.
    assert.equal((section.match(/<hp:cellSpan /g) ?? []).length, 5);
    assert.equal((section.match(/<hp:cellSz /g) ?? []).length, 5);
  } finally {
    await doc.close();
  }
});

test('the package is one a reader accepts: mimetype first and stored, every declared part present', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const out = await doc.applyHtml(doc.renderHtml({ full: false }));
    const zip = await JSZip.loadAsync(out.bytes);
    const names = Object.keys(zip.files).filter((name) => !name.endsWith('/'));
    assert.equal(names[0], 'mimetype', 'mimetype must be the first entry');
    assert.equal(await zip.file('mimetype').async('text'), 'application/hwp+zip');
    for (const part of ['version.xml', 'settings.xml', 'META-INF/container.xml', 'Contents/content.hpf', 'Contents/header.xml', 'Contents/section0.xml'])
      assert.ok(names.includes(part), `missing ${part}`);
    // container.xml declares a text preview as a root file, so the package holds one.
    assert.ok(names.includes('Preview/PrvText.txt'));
    assert.match(await zip.file('Preview/PrvText.txt').async('text'), /구분/);
    // Written with no compression, as the format asks: the stored bytes are the bytes.
    const raw = Buffer.from(out.bytes);
    const local = raw.indexOf(Buffer.from('mimetype', 'latin1'));
    assert.equal(raw.readUInt16LE(local - 30 + 8), 0, 'mimetype must be stored uncompressed');
  } finally {
    await doc.close();
  }
});

test('packaging the same document twice gives the same bytes', async () => {
  const html = await (async () => {
    const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
    try {
      return doc.renderHtml({ full: false });
    } finally {
      await doc.close();
    }
  })();
  const once = async () => {
    const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
    try {
      return (await doc.applyHtml(html.replace('1,000', '2,500'), { lineLayout: 'none' })).bytes;
    } finally {
      await doc.close();
    }
  };
  // A caller that builds the download on demand hands over the same file every time.
  assert.deepEqual(Buffer.from(await once()), Buffer.from(await once()));
});

test('no part of the original quietly goes missing', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const source = await entryNames(await hwpxZip(header(), sectionXml(mergedGrid(), { height: 3000 })));
    const out = await doc.applyHtml(doc.renderHtml({ full: false }));
    // Names, not how many: a part replaced by another keeps the count the same. The written package adds the
    // text preview container.xml declares, and drops nothing.
    const written = new Set(await entryNames(out.bytes));
    for (const name of source) assert.ok(written.has(name), `the written package dropped ${name}`);
    assert.deepEqual([...written].filter((name) => !source.includes(name)), ['Preview/PrvText.txt']);
  } finally {
    await doc.close();
  }
});

test('a value written into a cell is in the .hwpx, and the cell beside it is untouched', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html.replace('숙박', '숙박비'));
    assert.equal(out.applied.changed, 1);
    const { HwpxDocument } = await import('../dist/index.js');
    const back = await HwpxDocument.open(out.bytes.slice().buffer, `reopen-${process.pid}-${n++}`);
    try {
      const text = blocks(back.renderHtml({ full: false }));
      assert.ok(text.includes('숙박비'));
      assert.ok(text.includes('여비'), 'the cell beside it lost its text');
      assert.ok(text.includes('구분'));
    } finally {
      await back.close();
    }
  } finally {
    await doc.close();
  }
});

test('a measured line layout is written with textpos on every line', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const measurement = oneLinePerBlock(html);
    // One block wraps over three lines, as a long value in a narrow cell does.
    const wrapped = measurement.blocks.find((b) => b.text === '1,000');
    wrapped.lines = [
      { start: 0, top: 0, left: 0, width: 100, height: 20, baseline: 16, textHeight: 20 },
      { start: 2, top: 20, left: 0, width: 100, height: 20, baseline: 16, textHeight: 20 },
      { start: 4, top: 40, left: 0, width: 40, height: 20, baseline: 16, textHeight: 20 }
    ];
    const out = await doc.applyHtml(html, { measurement });
    assert.ok(out.applied.relaid >= 5, `only ${out.applied.relaid} paragraphs took a layout`);
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    const segs = [...section.matchAll(/<hp:lineseg ([^>]*)\/>/g)].map((m) => Object.fromEntries([...m[1].matchAll(/([a-zA-Z]+)="([^"]*)"/g)].map((a) => [a[1], a[2]])));
    // A lineseg without textpos crashes 한글, so there is never one.
    for (const seg of segs) assert.match(seg.textpos ?? '', /^\d+$/, `lineseg without textpos: ${JSON.stringify(seg)}`);
    // The wrapped paragraph carries one lineseg per measured line, at the offsets it starts them.
    const three = section.slice(section.indexOf('1,000'));
    const own = [...three.slice(0, three.indexOf('</hp:p>')).matchAll(/<hp:lineseg ([^>]*)\/>/g)].map((m) => /textpos="(\d+)"/.exec(m[1])[1]);
    assert.deepEqual(own, ['0', '2', '4']);
    // A pixel is 75 HWPUNIT, so 20px of line height is 1500.
    assert.match(three, /<hp:lineseg textpos="0" vertpos="0" vertsize="1500"/);
  } finally {
    await doc.close();
  }
});

test("lineLayout 'none' writes no layout at all, for when 한글 disagrees with ours", async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html.replace('1,000', '2,500'), { measurement: oneLinePerBlock(html), lineLayout: 'none' });
    assert.equal(out.applied.relaid, 0);
    assert.equal(out.applied.changed, 1);
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    assert.ok(!section.includes('<hp:lineseg'), 'a line position was written anyway');
    assert.ok(!section.includes('<hp:linesegarray'), 'a layout cache was written anyway');
    assert.match(section, /2,500/);
  } finally {
    await doc.close();
  }
});

test('the original layout cache never survives an edit, not even on a paragraph holding a table', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    // The fixture gives every paragraph a cache, including the one the table sits in.
    const out = await doc.applyHtml(doc.renderHtml({ full: false }).replace('여비', '여비 합계'), { lineLayout: 'none' });
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    assert.ok(!section.includes('<hp:linesegarray'), 'a stale cache would draw the new text on the old positions');
  } finally {
    await doc.close();
  }
});

test('a paragraph split in a cell becomes two, the new one in the same shape', async () => {
  const cell = (w, text) => ({ bf: 2, w, h: 3000, para: textPara(text, w) });
  const doc = await open(sectionXml(tableXml({ rows: [[cell(30000, '첫째 줄')]] }), { height: 4000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const one = html.slice(html.indexOf('<p '), html.indexOf('</p>', html.indexOf('<p ')) + 4);
    const out = await doc.applyHtml(html.replace(one, one + one.replace('첫째 줄', '둘째 줄')), { lineLayout: 'none' });
    assert.equal(out.applied.added, 1);
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    // The clone keeps the shapes it was cloned from, which is how it keeps the form's formatting.
    const paras = [...section.matchAll(/<hp:p [^>]*paraPrIDRef="(\d+)"[^>]*>[\s\S]*?<\/hp:p>/g)];
    assert.ok(section.includes('둘째 줄'));
    assert.ok(paras.length >= 2);
    assert.equal((section.match(/charPrIDRef="0"><hp:t>(첫째 줄|둘째 줄)/g) ?? []).length, 2);
  } finally {
    await doc.close();
  }
});

test('a cell emptied of its text keeps a paragraph, so it is still a cell', async () => {
  const cell = (w, text) => ({ bf: 2, w, h: 1500, para: textPara(text, w) });
  const doc = await open(sectionXml(tableXml({ rows: [[cell(20000, '안내'), cell(20000, '값')]] }), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html.replace(/<p [^>]*><span[^>]*>안내<\/span><\/p>/, ''), { lineLayout: 'none' });
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    assert.equal((section.match(/<hp:tc /g) ?? []).length, 2, 'a cell went missing');
    assert.ok(!section.includes('안내'));
    assert.ok(section.includes('값'));
  } finally {
    await doc.close();
  }
});

test('an image the edit added is reported rather than dropped in silence', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html.replace('</span></p>', '</span><img src="data:image/png;base64,iVBORw0KGgo=" alt=""/></p>'), { lineLayout: 'none' });
    const gap = out.gaps.find((g) => g.kind === 'image');
    assert.ok(gap, `an added image must be reported: ${JSON.stringify(out.gaps)}`);
    assert.match(gap.detail, /image\(s\)/);
  } finally {
    await doc.close();
  }
});

test('a row the grid has no place for is reported', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const row = html.slice(html.indexOf('<tr>'), html.indexOf('</tr>') + 5);
    const out = await doc.applyHtml(html.replace(row, `${row}<tr><td><p>추가</p></td></tr>`), { lineLayout: 'none' });
    const gap = out.gaps.find((g) => g.kind === 'structure');
    assert.ok(gap, `an added row must be reported: ${JSON.stringify(out.gaps)}`);
    assert.match(gap.detail, /table rows differ/);
  } finally {
    await doc.close();
  }
});

test('a grid the original does not have is reported, not quietly forced into it', async () => {
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    const out = await doc.applyHtml('<article class="hwp-doc"><table><tbody><tr><td><p>딴 표</p></td></tr></tbody></table></article>', { lineLayout: 'none' });
    assert.ok(out.gaps.some((g) => g.kind === 'structure'), `the grid difference must be reported: ${JSON.stringify(out.gaps)}`);
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    // The original grid is still the original's: a reader refuses a table whose rowCnt is not its row count.
    assert.match(section, /<hp:tbl [^>]*rowCnt="2"[^>]*colCnt="3"/);
    assert.equal((section.match(/<hp:tr>/g) ?? []).length, 2);
  } finally {
    await doc.close();
  }
});

test('a document whose written bytes do not read back is refused, not returned', async () => {
  const { HwpxDocument } = await import('../dist/index.js');
  const doc = await open(sectionXml(mergedGrid(), { height: 3000 }));
  try {
    // Drop the part a reader looks the section up through: the package is then one it would not open, and the
    // check that reopens the written bytes must refuse rather than hand it over.
    const fs = await import('../dist/fs/idb-fs.js');
    await fs.deleteFile(doc.docId, 'Contents/content.hpf');
    await assert.rejects(() => doc.applyHtml(doc.renderHtml({ full: false }), { lineLayout: 'none' }), /not a package a reader accepts/);
    void HwpxDocument;
  } finally {
    await doc.close();
  }
});

test("a picture the manifest does not name is reported, since a reader may not find it", async () => {
  const { unregisteredBinData } = await import('../dist/index.js');
  const entries = new Map([['BinData/BIN0001.png', 10], ['BinData/BIN0002.png', 10], ['Contents/header.xml', 1]]);
  const named = '<opf:manifest><opf:item id="BIN0001" href="BinData/BIN0001.png" media-type="image/png" isEmbeded="1"/></opf:manifest>';
  assert.deepEqual(unregisteredBinData(entries, named), ['BinData/BIN0002.png']);
  assert.deepEqual(unregisteredBinData(entries, ''), ['BinData/BIN0001.png', 'BinData/BIN0002.png']);
  assert.deepEqual(unregisteredBinData(new Map([['Contents/header.xml', 1]]), ''), []);
});

test('a package missing a part a reader insists on is named, part by part', async () => {
  const { hwpxPackageFaults } = await import('../dist/index.js');
  const hpf = '<opf:manifest><opf:item id="header" href="Contents/header.xml"/><opf:item id="section0" href="Contents/section0.xml"/></opf:manifest>';
  const whole = new Map([
    ['mimetype', 19],
    ['META-INF/container.xml', 1],
    ['Contents/content.hpf', 1],
    ['Contents/header.xml', 1],
    ['Contents/section0.xml', 1]
  ]);
  assert.deepEqual(hwpxPackageFaults(whole, hpf), []);
  // A section is found by its manifest id, not by its file name, so a missing id loses the section.
  assert.deepEqual(hwpxPackageFaults(whole, '<opf:manifest><opf:item id="header" href="Contents/header.xml"/></opf:manifest>'), ['content.hpf has no item id "section0"']);
  // An href is resolved against the package root.
  assert.deepEqual(hwpxPackageFaults(whole, hpf.replace('Contents/header.xml', '/Contents/header.xml')), ['content.hpf href is not relative to the package root: /Contents/header.xml']);
  // A chart registered in the manifest crashes 한글.
  assert.deepEqual(
    hwpxPackageFaults(new Map([...whole, ['Chart/chart0.xml', 1]]), hpf.replace('</opf:manifest>', '<opf:item id="chart0" href="Chart/chart0.xml"/></opf:manifest>')),
    ['a chart must not be registered in content.hpf: Chart/chart0.xml']
  );
  const missing = new Map(whole);
  missing.delete('Contents/header.xml');
  assert.deepEqual(hwpxPackageFaults(missing, hpf), ['missing Contents/header.xml', 'content.hpf names a part the package does not hold: Contents/header.xml']);
});

test('an empty paragraph still takes a line of its own', async () => {
  const doc = await open(sectionXml(tableXml({ rows: [[{ bf: 2, w: 30000, h: 3000, para: textPara('값', 30000) + emptyPara(0, 1000, 30000) }]] }), { height: 4000 }));
  try {
    const html = doc.renderHtml({ full: false });
    const out = await doc.applyHtml(html, { measurement: oneLinePerBlock(html) });
    const section = await (await JSZip.loadAsync(out.bytes)).file('Contents/section0.xml').async('text');
    // Both paragraphs of the cell carry a layout: the empty one keeps its height, or the row collapses.
    const cell = section.slice(section.indexOf('<hp:subList'), section.indexOf('</hp:subList>'));
    assert.equal((cell.match(/<hp:linesegarray>/g) ?? []).length, 2);
  } finally {
    await doc.close();
  }
});
