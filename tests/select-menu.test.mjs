import test from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { filterOptions, foldText, stepOption, typeaheadOption } from '../src/lib/ui/select-options.js';
import { placeMenu } from '../src/lib/ui/popover.js';

const options = ['Đỏ', 'Mục lục', 'Khóa', 'Mẫu'].map((label, i) => ({ value: i, label, disabled: label === 'Khóa' }));

test('option search ignores case and Vietnamese marks', () => {
  assert.equal(foldText('ĐỎ Mục'), 'do muc');
  assert.deepEqual(filterOptions(options, ' muc ').map(o => o.value), [1]);
  assert.deepEqual(filterOptions(options, 'do').map(o => o.value), [0]);
  assert.equal(filterOptions(options, ''), options);
});

test('keyboard moves skip disabled options and stop at both ends', () => {
  assert.equal(stepOption(options, -1, 1), 0);
  assert.equal(stepOption(options, 1, 1), 3);
  assert.equal(stepOption(options, 3, -1), 1);
  assert.equal(stepOption(options, 3, 1), 3);
  assert.equal(stepOption([], -1, 1), -1);
  assert.equal(typeaheadOption(options, 1, 'm'), 3);
  assert.equal(typeaheadOption(options, 3, 'm'), 1);
  assert.equal(typeaheadOption(options, 1, 'mu'), 1);
  assert.equal(typeaheadOption(options, 1, 'k'), 1);
});

test('menu flips up near the bottom and stays inside the viewport', () => {
  const down = placeMenu({ left: 10, top: 100, bottom: 130 }, 200, 250, 800, 600);
  assert.deepEqual(down, { left: 10, top: 134, maxHeight: 250, up: false });
  const up = placeMenu({ left: 700, top: 500, bottom: 530 }, 200, 250, 800, 600);
  assert.deepEqual(up, { left: 592, top: 246, maxHeight: 250, up: true });
  assert.ok(placeMenu({ left: 0, top: 100, bottom: 130 }, 200, 900, 800, 300).maxHeight <= 158);
});

test('every dropdown in the app uses the shared component', () => {
  const root = new URL('../src/', import.meta.url);
  for (const file of readdirSync(root, { recursive: true }).filter(f => f.endsWith('.svelte'))) {
    assert.doesNotMatch(readFileSync(new URL(file.replaceAll('\\', '/'), root), 'utf8'), /<(select|datalist)\b/, file);
  }
});
