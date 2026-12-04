import { test } from 'node:test';
import assert from 'node:assert/strict';
import { borderFill, headerXml, emptyPara, tableXml, sectionXml, render } from './hwpx-fixture.mjs';

const GRAD = '<hc:gradation type="LINEAR" angle="90" centerX="0" centerY="0" step="0" colorNum="2" stepCenter="50" alpha="0">' +
  '<hc:color value="#000000"/><hc:color value="#87CEEB"/></hc:gradation>';
const SOLID = ['SOLID', '0.12 mm', '#000000'];
const DASH = ['DASH', '0.12 mm', '#000000'];

test('a 2 mm gradient bar keeps its height and runs black → sky blue across the cell', async () => {
  const header = headerXml([borderFill({ id: 1 }), borderFill({ id: 2, brush: GRAD })], { smallCharHeight: 100 });
  // One cell, 2 mm (567 HWPUNIT) tall, 0.5 mm margins, holding an empty 1 pt paragraph.
  const bar = tableXml({ rows: [[{ bf: 2, w: 48000, h: 567, margin: 141, para: emptyPara(1, 100, 47718) }]] });
  const { svg, html } = await render(header, sectionXml(bar, { height: 567 }));

  const rect = svg[0].match(/<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" fill="url\(#(hwp-cell-grad-\d+)\)"/);
  assert.ok(rect, 'gradient cell rect');
  assert.equal(rect[4], '2.00');
  const grad = svg[0].match(new RegExp(`<linearGradient id="${rect[5]}" gradientUnits="userSpaceOnUse" x1="([\\d.]+)" y1="[\\d.]+" x2="([\\d.]+)" y2="[\\d.]+">(.*?)</linearGradient>`));
  assert.ok(grad, 'gradient definition');
  assert.equal(grad[1], rect[1]);
  assert.equal(Number(grad[2]).toFixed(2), (Number(rect[1]) + Number(rect[3])).toFixed(2));
  assert.equal(grad[3], '<stop offset="0.00%" stop-color="#000000"/><stop offset="100.00%" stop-color="#87CEEB"/>');

  // HTML: the cell height includes its padding, and the empty paragraph takes its own 1 pt size
  // rather than the page font, so the row is not blown up past 2 mm.
  assert.match(html, /\.hwp-doc td \{[^}]*box-sizing: border-box|td \{ vertical-align: top; box-sizing: border-box; \}/);
  assert.match(html, /height:2\.00mm;[^"]*background:linear-gradient\(90deg, #000000 0\.00%, #87CEEB 100\.00%\)/);
  assert.match(html, /<p style="font-size:0\.35mm;[^"]*">&#8203;<\/p>/);
});

test('a gradation wins over a face colour in the same fill brush', async () => {
  const brush = '<hc:winBrush faceColor="#FFFFFF" hatchColor="#000000" alpha="0"/>' + GRAD;
  const header = headerXml([borderFill({ id: 1 }), borderFill({ id: 2, brush })]);
  const t = tableXml({ rows: [[{ bf: 2, w: 20000, h: 1000 }]] });
  const { svg, html } = await render(header, sectionXml(t));
  assert.match(svg[0], /fill="url\(#hwp-cell-grad-\d+\)"/);
  assert.doesNotMatch(svg[0], /fill="#FFFFFF" stroke="none"/);
  assert.match(html, /background:linear-gradient/);
});

test("a nested table in an unindented paragraph keeps its right border inside the cell", async () => {
  // Outer 1×1 table (no borders). Its cell starts with a hanging-indented paragraph,
  // then a paragraph holding a dashed 1×1 table that nearly fills the cell.
  const header = headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: DASH })]);
  const hanging = `<hp:p id="0" paraPrIDRef="1" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>x</hp:t></hp:run>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="47000" flags="393216"/></hp:linesegarray></hp:p>`;
  const inner = tableXml({ rows: [[{ bf: 2, w: 47100, h: 3000 }]], outMargin: 140 });
  const holder = `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">${inner}<hp:t/></hp:run>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="1600" vertsize="3280" textheight="3280" baseline="2788" spacing="600" horzpos="0" horzsize="47000" flags="393216"/></hp:linesegarray></hp:p>`;
  const outer = tableXml({ rows: [[{ bf: 1, w: 48000, h: 6000, margin: 500, para: hanging + holder }]] });
  // paraPr 1: 내어쓰기 6 mm.
  const withHanging = header.replace('</hh:paraProperties>',
    '<hh:paraPr id="1" tabPrIDRef="0" condense="0"><hh:align horizontal="LEFT" vertical="BASELINE"/>' +
    '<hh:margin><hc:intent value="-1700" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/></hh:margin>' +
    '<hh:lineSpacing type="PERCENT" value="160" unit="HWPUNIT"/></hh:paraPr></hh:paraProperties>').replace('<hh:paraProperties itemCnt="1">', '<hh:paraProperties itemCnt="2">');
  const { svg } = await render(withHanging, sectionXml(outer, { height: 6000 }));

  const clip = svg[0].match(/<clipPath id="cell-clip-\d+"><rect x="([\d.]+)" y="[\d.]+" width="([\d.]+)"/);
  assert.ok(clip, 'outer cell clip');
  const clipRight = Number(clip[1]) + Number(clip[2]);
  const dashedV = [...svg[0].matchAll(/<line x1="([\d.]+)" y1="[\d.]+" x2="([\d.]+)" y2="[\d.]+" stroke="#000000" stroke-width="0.12" stroke-dasharray/g)]
    .filter((m) => m[1] === m[2]).map((m) => Number(m[1]));
  assert.equal(dashedV.length, 2, 'left and right dashed borders');
  const [left, right] = dashedV.sort((a, b) => a - b);
  assert.ok(right + 0.06 <= clipRight + 1e-6, `right border ${right} inside the cell clip ${clipRight}`);
  // It starts at the cell's text start (margin 500 + outMargin 140), not 6 mm further right.
  const hu = (n) => n * 25.4 / 7200;
  assert.ok(Math.abs(left - hu(5669 + 500 + 140)) < 0.05, `left border at ${left}`);
});

test('a centred paragraph centres its inline table', async () => {
  const header = headerXml([borderFill({ id: 1 }), borderFill({ id: 2, left: SOLID })]).replace('horizontal="LEFT"', 'horizontal="CENTER"');
  const t = tableXml({ rows: [[{ bf: 2, w: 20000, h: 1000 }]] });
  const outer = tableXml({ rows: [[{ bf: 1, w: 48000, h: 3000, para:
    `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">${t}<hp:t/></hp:run>` +
    `<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="0" horzpos="0" horzsize="48000" flags="393216"/></hp:linesegarray></hp:p>` }]] });
  const { svg, html } = await render(header, sectionXml(outer, { height: 3000 }));
  const v = [...svg[0].matchAll(/<line x1="([\d.]+)" y1="[\d.]+" x2="([\d.]+)"/g)].filter((m) => m[1] === m[2]).map((m) => Number(m[1])).sort((a, b) => a - b);
  const hu = (n) => n * 25.4 / 7200;
  const outerX = 5669 * 25.4 / 7200;
  assert.ok(Math.abs(v[0] - (outerX + hu(14000))) < 0.05, `inner table left ${v[0]}`);
  assert.ok(Math.abs(v[v.length - 1] - (outerX + hu(34000))) < 0.05, `inner table right ${v[v.length - 1]}`);
  assert.match(html, /table-layout:fixed;margin-left:auto;margin-right:auto/);
});
