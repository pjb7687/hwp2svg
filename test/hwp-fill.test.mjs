import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseBorderFill } from '../dist/hwp/hwp-docinfo.js';
import { parseRectComponentFill, parseParaText, applyCharShapes } from '../dist/hwp/hwp-section.js';

/** Little-endian byte builder. */
class Bytes {
  constructor() { this.a = []; }
  u8(v) { this.a.push(v & 255); return this; }
  u16(v) { return this.u8(v).u8(v >> 8); }
  u32(v) { return this.u16(v).u16(v >>> 16); }
  rgb(r, g, b) { return this.u8(r).u8(g).u8(b).u8(0); } // COLORREF 0x00BBGGRR
  str(s) { for (const c of s) this.u8(c.charCodeAt(0)); return this; }
  zeros(n) { for (let i = 0; i < n; i++) this.u8(0); return this; }
  get bytes() { return new Uint8Array(this.a); }
}

/** 그러데이션 as Hancom writes it: BYTE type, INT32 angle/centerX/centerY/step, UINT32 count, colours. */
const gradation = (b, { type = 1, angle = 90, cx = 0, cy = 0, step = 40, colors }) => {
  b.u8(type).u32(angle).u32(cx).u32(cy).u32(step).u32(colors.length);
  for (const c of colors) b.rgb(...c);
  return b;
};

test('BorderFill gradient: every field, read before the image fill', () => {
  // attr, 4 borders (type, width, colour), diagonal
  const b = new Bytes().u16(0);
  for (let i = 0; i < 4; i++) b.u8(1).u8(1).rgb(0, 0, 0);
  b.u8(0).u8(0).rgb(0, 0, 0);
  b.u32(4 | 2); // gradient + image
  gradation(b, { angle: 90, cx: 10, cy: 20, step: 40, colors: [[0, 0, 0], [0x87, 0xce, 0xeb]] });
  b.u8(5).u8(0).u8(0).u8(0).u16(1); // image: RESIZE, bindata 1
  b.u32(1).u8(30);                  // 추가 채우기 속성: 번짐 중심 30
  b.u8(0).u8(0);                    // alpha bytes
  const bf = parseBorderFill(b.bytes, 7);
  assert.equal(bf.gradientType, 1);
  assert.equal(bf.gradientAngle, 90);
  assert.equal(bf.gradientCenterX, 10);
  assert.equal(bf.gradientCenterY, 20);
  assert.equal(bf.gradientStep, 40);
  assert.equal(bf.gradientStepCenter, 30);
  assert.deepEqual(bf.gradientColors, [0x000000, 0xebce87]);
  assert.equal(bf.imageBinDataId, 1);
  assert.equal(bf.imageFillType, 5);
});

test('BorderFill gradient with more than two colours skips the change positions', () => {
  const b = new Bytes().u16(0);
  for (let i = 0; i < 5; i++) b.u8(0).u8(0).rgb(0, 0, 0);
  b.u32(4).u8(1).u32(0).u32(0).u32(0).u32(0).u32(3);
  b.u32(0).u32(50).u32(100);                                    // positions
  b.rgb(255, 0, 0).rgb(0, 255, 0).rgb(0, 0, 255);
  b.u32(1).u8(50);
  const bf = parseBorderFill(b.bytes, 1);
  assert.deepEqual(bf.gradientColors, [0x0000ff, 0x00ff00, 0xff0000]);
  assert.equal(bf.gradientStepCenter, 50);
});

/** First SHAPE_COMPONENT record of a '$rec' with the given fill bytes. */
function rectComponent(fill) {
  const b = new Bytes().str('cer$').str('cer$'); // ctrl ids, stored reversed
  b.zeros(42);                                    // 개체 요소 공통 속성
  b.u16(0).zeros(48);                             // rendering info: cnt 0 + translation matrix
  b.rgb(0x12, 0x34, 0x56).u32(33).u32(0).u8(0);   // 테두리 선 정보: 13 bytes
  for (const v of fill.a) b.u8(v);
  return b.bytes;
}

test('rectangle fill starts after the 13-byte line info', () => {
  const fill = gradation(new Bytes().u32(4), { angle: 90, cx: 1, cy: 2, step: 51, colors: [[255, 255, 255], [0x11, 0x11, 0x11]] }).u32(1).u8(52).u8(0);
  const r = parseRectComponentFill(rectComponent(fill));
  assert.equal(r.borderColor, '#123456');
  assert.equal(r.borderWidth, 33);
  assert.deepEqual(r.fill, {
    kind: 'gradient', gradientType: 1, gradientAngle: 90, gradientCenterX: 1, gradientCenterY: 2,
    gradientStep: 51, gradientStepCenter: 52, gradientColors: ['#FFFFFF', '#111111'],
  });
  const solid = parseRectComponentFill(rectComponent(new Bytes().u32(1).rgb(0xff, 0xcc, 0x66).rgb(0, 0, 0).u32(-1).u32(0).u8(0)));
  assert.deepEqual(solid.fill, { kind: 'solid', color: '#FFCC66' });
  const none = parseRectComponentFill(rectComponent(new Bytes().u32(0).u32(0)));
  assert.deepEqual(none.fill, { kind: 'none' });
});

test('TAB is an eight-WCHAR inline control (HWP 5.0 table 6)', () => {
  // "A" TAB(+6 WCHAR payload + closing 0x0009) "B" para-break
  const b = new Bytes().u16(0x41).u16(9).zeros(12).u16(9).u16(0x42).u16(13);
  const r = parseParaText(b.bytes);
  assert.deepEqual(r.runs.map((x) => x.text), ['A', '\t', 'B']);
  assert.deepEqual(r.tabPositions, [1]);
  // A char shape starting at WCHAR 9 (the B) applies to B only.
  const shapes = new Bytes().u32(0).u32(1).u32(9).u32(2).bytes;
  const runs = applyCharShapes(r.runs, shapes, 2, r.allCtrlPositions, r.tabPositions);
  assert.deepEqual(runs.map((x) => [x.text, x.charPrId]), [['A', 1], ['\t', 1], ['B', 2]]);
  // A nonconforming tab still reads as one character.
  const legacy = parseParaText(new Bytes().u16(0x41).u16(9).u16(0x42).u16(13).bytes);
  assert.deepEqual(legacy.runs.map((x) => x.text), ['A', '\t', 'B']);
  assert.deepEqual(legacy.tabPositions, []);
});
