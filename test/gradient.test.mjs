import { test } from 'node:test';
import assert from 'node:assert/strict';
import { linearAxis, linearStops, rampStops, svgGradation, cssGradation } from '../dist/renderer/gradient.js';

const near = (a, b, eps = 1e-6) => assert.ok(Math.abs(a - b) <= eps, `${a} ≈ ${b}`);

test('linear axis follows (sin a, -cos a) and spans the whole box', () => {
  // angle 0 runs bottom → top, 90 left → right, 180 top → bottom.
  let a = linearAxis(0, 10, 20, 100, 2);
  near(a.x1, 60); near(a.y1, 22); near(a.x2, 60); near(a.y2, 20);
  a = linearAxis(90, 10, 20, 100, 2);
  near(a.x1, 10); near(a.y1, 21); near(a.x2, 110); near(a.y2, 21);
  a = linearAxis(180, 10, 20, 100, 2);
  near(a.y1, 20); near(a.y2, 22);
  // 45°: the projection of the box onto the axis is covered exactly.
  a = linearAxis(45, 0, 0, 100, 2);
  const len = Math.hypot(a.x2 - a.x1, a.y2 - a.y1);
  near(len, (100 + 2) * Math.SQRT1_2, 1e-9);
});

test('a one-way bar: first colour at the centre end, last colour at the far end', () => {
  // 가로 막대, 기울임 90, 중심 (0,0): black at the left edge, sky blue at the right.
  const spec = { type: 'LINEAR', angle: 90, centerX: 0, centerY: 0, step: 0, stepCenter: 50, colors: ['#000000', '#87CEEB'] };
  const stops = linearStops(spec, 0, 0, 170, 2);
  assert.deepEqual(stops, [{ offset: 0, color: '#000000' }, { offset: 1, color: '#87CEEB' }]);
  // Centre at the right end flips the ramp.
  const flipped = linearStops({ ...spec, centerX: 100 }, 0, 0, 170, 2);
  assert.deepEqual(flipped.map((s) => s.color), ['#87CEEB', '#000000']);
  near(flipped[0].offset, 0); near(flipped[1].offset, 1);
});

test('centre 50 mirrors the ramp around the middle', () => {
  const stops = linearStops({ angle: 90, centerX: 50, centerY: 0, colors: ['#000000', '#FFFFFF'] }, 0, 0, 100, 10);
  assert.deepEqual(stops.map((s) => [Number(s.offset.toFixed(6)), s.color]), [
    [0, '#FFFFFF'], [0.5, '#000000'], [0.5, '#000000'], [1, '#FFFFFF'],
  ]);
});

test('번짐 정도 makes flat bands and 번짐 중심 moves the middle of the ramp', () => {
  const bands = rampStops({ step: 4, stepCenter: 50, colors: ['#000000', '#FFFFFF'] });
  assert.equal(bands.length, 8);
  assert.deepEqual(bands.map((s) => s.color), ['#000000', '#000000', '#555555', '#555555', '#AAAAAA', '#AAAAAA', '#FFFFFF', '#FFFFFF']);
  assert.deepEqual(bands.map((s) => s.offset), [0, 0.25, 0.25, 0.5, 0.5, 0.75, 0.75, 1]);
  // stepCenter 20: the middle band boundary (m = 0.5) lands at 0.2.
  const shifted = rampStops({ step: 2, stepCenter: 20, colors: ['#000000', '#FFFFFF'] });
  near(shifted[1].offset, 0.2);
  // Smooth ramp with an off-centre midpoint.
  const smooth = rampStops({ step: 0, stepCenter: 30, colors: ['#000000', '#808080', '#FFFFFF'] });
  assert.deepEqual(smooth.map((s) => s.offset), [0, 0.3, 1]);
});

test('SVG and CSS output', () => {
  const spec = { type: 'LINEAR', angle: 90, centerX: 0, centerY: 0, step: 0, colors: ['#000000', '#87CEEB'] };
  const { defs, fill } = svgGradation(spec, 'g1', 20, 30, 170, 2);
  assert.equal(fill, 'url(#g1)');
  assert.match(defs, /<linearGradient id="g1" gradientUnits="userSpaceOnUse" x1="20.00" y1="31.00" x2="190.00" y2="31.00">/);
  assert.match(defs, /<stop offset="0.00%" stop-color="#000000"\/><stop offset="100.00%" stop-color="#87CEEB"\/>/);
  assert.equal(cssGradation(spec, 170, 2), 'background:linear-gradient(90deg, #000000 0.00%, #87CEEB 100.00%)');
  const radial = svgGradation({ ...spec, type: 'RADIAL', centerX: 50, centerY: 50 }, 'g2', 0, 0, 6, 8);
  assert.match(radial.defs, /<radialGradient id="g2" gradientUnits="userSpaceOnUse" cx="3.00" cy="4.00" r="5.00">/);
});
