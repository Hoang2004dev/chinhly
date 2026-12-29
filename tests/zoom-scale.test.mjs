import test from 'node:test';
import assert from 'node:assert/strict';
import { sliderToZoom, stepZoom, zoomToSlider } from '../src/lib/ui/zoom-scale.js';

test('zoom slider keeps 100% in the middle and every position survives a round trip', () => {
  assert.equal(zoomToSlider(25), 0);
  assert.equal(zoomToSlider(100), 50);
  assert.equal(zoomToSlider(500), 100);
  for (let v = 0; v <= 100; v++) assert.equal(zoomToSlider(sliderToZoom(v)), v);
});

test('zoom slider clamps bad input and the buttons step to the next multiple of ten', () => {
  assert.equal(zoomToSlider(NaN), 50);
  assert.equal(sliderToZoom(999), 500);
  assert.equal(stepZoom(93, 1), 100);
  assert.equal(stepZoom(93, -1), 90);
  assert.equal(stepZoom(100, -1), 90);
  assert.equal(stepZoom(25, -1), 25);
  assert.equal(stepZoom(500, 1), 500);
});
