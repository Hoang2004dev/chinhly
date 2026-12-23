import test from 'node:test';
import assert from 'node:assert/strict';
import { findMissingVolumes, formatMissingVolumes } from '../src/lib/missing-volumes.js';

const tabs = (...names) => names.map(name => ({name}));

test('combines box-volume and bare names to identify missing volumes', () => {
  const result = findMissingVolumes(tabs('1-1', '1-2', '3', '2-4', '2-6'));
  assert.equal(formatMissingVolumes(result), '5');
  assert.equal(result.count, 1n);
  assert.equal(result.max, 6n);
});

test('handles annotations, subnumbers and duplicates using the sorting parser', () => {
  const result = findMissingVolumes(tabs('1-1', '2-3.1', '2-3,2 (ghi chú)', '3-5 tên', '5', 'Bìa', '6a', '7/8'));
  assert.equal(formatMissingVolumes(result), '2, 4');
  assert.equal(result.present, 4);
  assert.deepEqual(result.unrecognized, ['7/8']);
});

test('a volume without a box still counts when a name follows it', () => {
  const result = findMissingVolumes(tabs('1-1', '2 (Đàm Linh)', '1-4 (A)'));
  assert.equal(formatMissingVolumes(result), '3');
  assert.deepEqual(result.unrecognized, []);
});

test('reports from one and compresses large gaps without expanding them', () => {
  const result = findMissingVolumes(tabs('100000000000000000000'));
  assert.equal(result.count, 99999999999999999999n);
  assert.equal(formatMissingVolumes(result), '1–99999999999999999999');
});

test('does not claim a complete sequence when no volume is recognizable', () => {
  const result = findMissingVolumes(tabs('Bìa', '0', '1-0', '12/3'));
  assert.equal(result.max, null);
  assert.deepEqual(result.unrecognized, ['0', '1-0', '12/3']);
});
