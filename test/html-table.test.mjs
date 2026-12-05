import { test } from 'node:test';
import assert from 'node:assert/strict';
import { borderFill, headerXml, tableXml, sectionXml, render } from './hwpx-fixture.mjs';

const SOLID = ['SOLID', '0.12 mm', '#000000'];
const header = () => headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: SOLID })]);
const cell = (w, extra = {}) => ({ bf: 2, w, h: 1500, ...extra });

for (const side of ['TOP', 'BOTTOM']) {
  test(`a ${side} caption stays on that side of the table, the gap kept as its padding`, async () => {
    const t = tableXml({ rows: [[cell(20000), cell(28000)]], caption: { side, gap: 850, text: 'CAP' } });
    const { html } = await render(header(), sectionXml(t, { height: 3000 }));
    const s = side.toLowerCase();
    const pad = s === 'top' ? '0 0 3.00mm 0' : '3.00mm 0 0 0';
    const m = html.match(/<table [^>]*>(<caption [^>]*>)(.*?)<\/caption><colgroup>/);
    assert.ok(m, 'caption is the first child of its table');
    assert.equal(m[1], `<caption data-hwp-caption="${s}" style="caption-side:${s};padding:${pad};text-align:left">`);
    assert.match(m[2], /<p [^>]*><span[^>]*>CAP<\/span><\/p>/);
    assert.equal((html.match(/<caption/g) ?? []).length, 1);
  });
}

test('a LEFT or RIGHT caption sits beside the table in a flex row, on its own side', async () => {
  for (const side of ['LEFT', 'RIGHT']) {
    const t = tableXml({ rows: [[cell(30000)]], caption: { side, gap: 567, width: 8504, text: 'SIDE', vertAlign: 'CENTER' } });
    const { html } = await render(header(), sectionXml(t, { height: 3000 }));
    const s = side.toLowerCase();
    const row = html.match(new RegExp(`<div class="hwp-captioned" data-hwp-caption="${s}" style="display:flex;align-items:flex-start;justify-content:flex-start;column-gap:2.00mm">(.*?)</div>$`, 'm'));
    assert.ok(row, `${side} caption row`);
    const cap = row[1].indexOf('<div class="hwp-caption" style="flex:0 0 30.00mm;align-self:center">');
    const table = row[1].indexOf('<table ');
    assert.ok(cap >= 0 && table >= 0);
    assert.ok(s === 'left' ? cap < table : table < cap, `${side}: caption ${s === 'left' ? 'before' : 'after'} the table`);
    assert.doesNotMatch(html, /<caption/);
  }
});

test('a table without a caption gets no caption element', async () => {
  const { html } = await render(header(), sectionXml(tableXml({ rows: [[cell(20000)]] })));
  assert.doesNotMatch(html, /<caption|hwp-captioned/);
});

test('the last column keeps its right border, merged or not, in HTML and SVG', async () => {
  // Row 1: three cells; row 2: one cell, then one spanning the last two columns.
  const t = tableXml({ rows: [[cell(16000), cell(16000), cell(16000)], [cell(16000), cell(32000, { colSpan: 2 })]], colCnt: 3 });
  const { html, svg } = await render(header(), sectionXml(t, { height: 3000 }));

  // The columns add up to the declared table width, so nothing pushes the last column past it.
  const declared = Number(html.match(/<table [^>]*style="[^"]*width:([\d.]+)mm/)[1]);
  const cols = [...html.matchAll(/<col style="width:([\d.]+)mm"\/>/g)].map((m) => Number(m[1]));
  assert.equal(cols.length, 3);
  assert.ok(Math.abs(cols.reduce((a, b) => a + b, 0) - declared) < 0.011, `${cols} vs ${declared}`);

  const rows = [...html.matchAll(/<tr>(.*?)<\/tr>/g)].map((m) => [...m[1].matchAll(/<td ([^>]*)>/g)].map((c) => c[1]));
  assert.equal(rows.length, 2);
  for (const row of rows) assert.match(row.at(-1), /border-right:0\.12mm solid #000000/);
  assert.match(rows[1].at(-1), /colspan="2"/);

  // SVG: a vertical line on the table's right edge covers both rows.
  const v = [...svg[0].matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="([\d.]+)" y2="([\d.]+)"/g)]
    .filter((m) => m[1] === m[3]).map((m) => ({ x: Number(m[1]), y1: Number(m[2]), y2: Number(m[4]) }));
  const right = Math.max(...v.map((l) => l.x));
  const atRight = v.filter((l) => Math.abs(l.x - right) < 1e-6);
  assert.equal(atRight.length, 2, 'one right-edge segment per row');
  const left = Math.min(...v.map((l) => l.x));
  assert.ok(Math.abs(right - left - declared) < 0.02, `right edge ${right} at the declared width from ${left}`);
});
