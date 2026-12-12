// The shape of HTML that can be written back out as HWPX (src/hwpx/html-rules.ts). Every rule is something
// hwpx/html-apply.ts cannot carry, so the renderer's own output must pass: that is the check on the rules.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { borderFill, headerXml, tableXml, sectionXml, textPara, hwpxZip } from './hwpx-fixture.mjs';

const SOLID = ['SOLID', '0.12 mm', '#000000'];
const header = () => headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: SOLID, right: SOLID, top: SOLID, bottom: SOLID })]);
const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==';

let n = 0;
async function rendered(section) {
  const { HwpxDocument } = await import('../dist/index.js');
  const doc = await HwpxDocument.open(await hwpxZip(header(), section), `rules-${process.pid}-${n++}`);
  try {
    return { full: doc.renderHtml({ full: true, title: 't' }), fragment: doc.renderHtml({ full: false }) };
  } finally {
    await doc.close();
  }
}

const check = async (html) => (await import('../dist/index.js')).checkHtml(html);

test('the renderer\'s own output passes, so the rules describe the format and not a preference', async () => {
  const cell = (w, text) => ({ bf: 2, w, h: 1500, para: textPara(text, w) });
  const table = tableXml({ rows: [[cell(20000, '구분'), cell(20000, '금액')], [cell(20000, '여비'), cell(20000, '1,000')]] });
  const { full, fragment } = await rendered(sectionXml(table, { height: 4000 }));
  assert.deepEqual(await check(full), []);
  assert.deepEqual(await check(fragment), []);
});

test('a side caption passes, though it is a flex row: hp:caption keeps the table\'s side', async () => {
  // The renderer has no other way to put a caption beside a table, and the document model does, so this is the
  // one place display:flex is carried rather than lost.
  const table = tableXml({ rows: [[{ bf: 2, w: 30000, h: 1500, para: textPara('값', 30000) }]], caption: { side: 'LEFT', gap: 567, width: 8504, text: '표 1' } });
  const { full } = await rendered(sectionXml(table, { height: 3000 }));
  assert.match(full, /class="hwp-captioned"[^>]*display:flex/, 'the fixture must actually produce a flex row');
  assert.deepEqual(await check(full), []);
});

test('a block inside a paragraph is refused: one paragraph is one paragraph', async () => {
  const faults = await check('<article><p>앞말<div>안쪽</div></p></article>');
  assert.equal(faults.length, 1);
  assert.match(faults[0].what, /<div> inside a paragraph/);
  assert.match(faults[0].why, /one paragraph of the document is one paragraph element/);
  assert.match(faults[0].instead, /close the paragraph/);
  // A table inside one says what to do with the table.
  const table = await check('<article><p><table><tr><td>칸</td></tr></table></p></article>');
  assert.ok(table.some((f) => /<table> inside a paragraph/.test(f.what) && /between paragraphs/.test(f.instead)));
  // Between paragraphs it is fine.
  assert.deepEqual(await check('<article><p>앞말</p><table><tr><td><p>칸</p></td></tr></table><p>뒷말</p></article>'), []);
});

test('layout the document model cannot express is refused, and named with the value', async () => {
  for (const [style, expected] of [
    ['display:flex', 'display: flex on <div>'],
    ['display:grid', 'display: grid on <div>'],
    ['position:absolute', 'position: absolute on <div>'],
    ['float:left', 'float: left on <div>'],
    ['transform:rotate(2deg)', 'transform: rotate(2deg) on <div>'],
    ['column-count:2', 'column-count: 2 on <div>']
  ]) {
    const faults = await check(`<article><div style="${style}"><p>글</p></div></article>`);
    assert.equal(faults.length, 1, `${style} → ${JSON.stringify(faults)}`);
    assert.equal(faults[0].what, expected);
    assert.ok(faults[0].why && faults[0].instead, 'a violation must say why and what instead');
  }
  // Styling the writer never reads is not a rule: it comes from the original document, not the HTML.
  assert.deepEqual(await check('<article><p style="color:#ff0000;font-size:4.94mm;text-align:center;line-height:1.6">글</p></article>'), []);
});

test('a cell fill passes, though it is a background image: hc:imgBrush carries it', async () => {
  assert.deepEqual(await check(`<article><table><tr><td style="background:url(${PNG}) center/cover no-repeat"><p>칸</p></td></tr></table></article>`), []);
});

test('an element with nothing the document can hold is refused', async () => {
  for (const markup of ['<svg></svg>', '<canvas></canvas>', '<iframe></iframe>', '<textarea></textarea>', '<input>']) {
    const faults = await check(`<article><p>앞</p>${markup}</article>`);
    assert.equal(faults.length, 1, `${markup} → ${JSON.stringify(faults)}`);
    assert.match(faults[0].what, /^<[a-z]+>$/);
  }
  assert.match((await check('<article><svg></svg></article>'))[0].instead, /data: URI/);
});

test('markup that cannot be read at all is the first thing reported, not thrown', async () => {
  // A void element given a closing tag is the mistake a model actually makes.
  const faults = await check('<article><p>앞</p><input></input></article>');
  assert.equal(faults.length, 1);
  assert.match(faults[0].what, /cannot be parsed/);
  assert.match(faults[0].instead, /leave a void element/);
});

test('a picture must carry its own bytes and a size that converts exactly', async () => {
  assert.deepEqual(await check(`<article><p><img src="${PNG}" style="width:20.00mm;height:10.00mm"></p></article>`), []);
  // px and pt convert exactly too.
  assert.deepEqual(await check(`<article><p><img src="${PNG}" style="width:200px;height:100px"></p></article>`), []);

  const linked = await check('<article><p><img src="https://example.invalid/a.png" style="width:20mm;height:10mm"></p></article>');
  assert.ok(linked.some((f) => /nothing is fetched/.test(f.why) && /data: URI/.test(f.instead)));

  const relative = await check(`<article><p><img src="${PNG}" style="width:50%;height:10mm"></p></article>`);
  assert.ok(relative.some((f) => /an image width of 50%/.test(f.what) && /convert exactly/.test(f.why)));

  const sizeless = await check(`<article><p><img src="${PNG}"></p></article>`);
  assert.deepEqual(sizeless.map((f) => f.what).sort(), ['an image with no height', 'an image with no width']);
  // The violation says where to look.
  assert.match(sizeless[0].where, /document/);
});

test('a violation names the paragraph it is in by its text', async () => {
  const faults = await check('<article><p>첫째</p><p>문제가 있는 문단<div>안쪽</div></p></article>');
  assert.equal(faults.length, 1);
  assert.match(faults[0].where, /문제가 있는 문단/);
});

test('an image sized by its attributes is corrected to a size the writer reads', async () => {
  const { normalizeHtml } = await import('../dist/index.js');
  const out = normalizeHtml(`<p><img src="${PNG}" width="200" height="100" alt=""></p>`);
  assert.equal(out.changed, 1);
  // 200px is 200/96 inch, which is 52.92mm.
  assert.match(out.html, /style="width:52\.92mm;height:26\.46mm"/);
  assert.deepEqual(await check(`<article>${out.html}</article>`), []);
  // One that already says what it is is left alone.
  const kept = normalizeHtml(`<p><img src="${PNG}" style="width:20mm;height:10mm"></p>`);
  assert.equal(kept.changed, 0);
});

test('a wrapper that says nothing is removed; one that says something is kept', async () => {
  const { normalizeHtml } = await import('../dist/index.js');
  const out = normalizeHtml('<div><p>글</p></div>');
  assert.equal(out.changed, 1);
  assert.equal(out.html, '<p>글</p>');
  // A wrapper carrying anything at all stays: removing it could change what the document says.
  assert.equal(normalizeHtml('<div class="hwp-captioned"><p>글</p></div>').changed, 0);
  assert.equal(normalizeHtml('<div style="display:flex"><p>글</p></div>').changed, 0);
  // Nothing to unwrap leaves the document alone.
  assert.equal(normalizeHtml('<p>글</p>').changed, 0);
});

test('what cannot be corrected without guessing is reported, not corrected', async () => {
  const { normalizeHtml } = await import('../dist/index.js');
  // A percentage width, a flex row and a linked image all need a decision about what was meant.
  for (const html of [
    `<p><img src="${PNG}" style="width:50%;height:10mm"></p>`,
    '<div style="display:flex"><p>글</p></div>',
    '<p><img src="https://example.invalid/a.png" style="width:20mm;height:10mm"></p>'
  ]) {
    assert.equal(normalizeHtml(html).changed, 0, html);
    assert.ok((await check(`<article>${normalizeHtml(html).html}</article>`)).length > 0, html);
  }
});
