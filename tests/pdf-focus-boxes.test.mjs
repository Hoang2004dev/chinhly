import test from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_FOCUS_BOXES, normalizeFocusBoxes, resizeFocusBoxes, adjustFocusBox,
  focusPageRect, focusViewportRect, revealFocusInterval, focusShortcut
} from '../src/lib/pdf/focus-boxes.js';

const almost = (actual, expected) => {
  for (const key of Object.keys(expected)) assert.ok(Math.abs(actual[key] - expected[key]) < 1e-9, key);
};

test('changing the count keeps prior positions and saves normalized page coordinates', () => {
  const original = [{ x: 0.2, y: 0.3, width: 0.4, height: 0.5 }];
  const expanded = resizeFocusBoxes(original, 4);
  assert.equal(expanded.length, 4);
  assert.deepEqual(normalizeFocusBoxes(JSON.parse(JSON.stringify(expanded))), expanded);
  assert.deepEqual(resizeFocusBoxes(expanded, 1), original);
  assert.deepEqual(normalizeFocusBoxes(undefined), []);
  assert.equal(resizeFocusBoxes(original, MAX_FOCUS_BOXES + 1).length, MAX_FOCUS_BOXES);
  almost(normalizeFocusBoxes([{ x: -0.2, y: 0.75, width: 2, height: 0.5 }])[0],
    { x: 0, y: 0.75, width: 1, height: 0.25 });
});

test('moving and resizing keep the box in the page and retain opposite edges', () => {
  const box = { x: 0.25, y: 0.25, width: 0.5, height: 0.5 };
  almost(adjustFocusBox(box, 'move', -1, 1), { x: 0, y: 0.5, width: 0.5, height: 0.5 });
  almost(adjustFocusBox(box, 'nw', 1, -1), { x: 0.74, y: 0, width: 0.01, height: 0.75 });
  almost(adjustFocusBox(box, 'se', 1, -1), { x: 0.25, y: 0.25, width: 0.75, height: 0.01 });
});

test('the aperture follows page geometry, rotation, zoom and both scroll axes', () => {
  const box = { x: 0.125, y: 0.25, width: 0.25, height: 0.5 };
  const page = { y: 100, width: 400, height: 800 };
  almost(focusPageRect(box, page, 440, 0), { x: 70, y: 300, width: 100, height: 400 });
  almost(focusPageRect(box, page, 440, 180), { x: 270, y: 300, width: 100, height: 400 });
  const turned = { ...page, width: 800, height: 400 };
  const rect = focusPageRect(box, turned, 840, 90);
  almost(rect, { x: 220, y: 150, width: 400, height: 100 });
  almost(focusPageRect(box, turned, 840, 270), { x: 220, y: 350, width: 400, height: 100 });
  almost(focusViewportRect(rect, 300, 160, 400, 200), { x: 0, y: 0, width: 0.8, height: 0.45 });
  almost(focusViewportRect(rect, 700, 300, 400, 200), { x: 0, y: 0, width: 0, height: 0 });
  assert.equal(revealFocusInterval(0, 200, 250, 50), 112);
  assert.equal(revealFocusInterval(240, 200, 250, 50), 238);
  assert.equal(revealFocusInterval(0, 200, 250, 300), 250);
});

test('single digits switch immediately unless they start a valid two-digit box number', () => {
  assert.deepEqual(focusShortcut('', '4', 4), { number: 4, pending: '' });
  assert.equal(focusShortcut('', '5', 4), null);
  assert.equal(focusShortcut('', 'Alt+1', 12), null);
  assert.deepEqual(focusShortcut('', '1', 12), { number: 0, pending: '1' });
  assert.deepEqual(focusShortcut('1', 'Enter', 12), { number: 1, pending: '' });
  assert.deepEqual(focusShortcut('1', '0', 12), { number: 10, pending: '' });
  assert.deepEqual(focusShortcut('1', '2', 12), { number: 12, pending: '' });
  assert.deepEqual(focusShortcut('1', '3', 12), { number: 3, pending: '' });
});
