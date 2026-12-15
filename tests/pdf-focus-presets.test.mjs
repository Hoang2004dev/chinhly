import test from 'node:test';
import assert from 'node:assert/strict';
import { normalizeFocusBoxes, resizeFocusBoxes } from '../src/lib/pdf/focus-boxes.js';
import { addFocusPreset, focusPresetStorageKey, loadFocusPresets, saveFocusPresets } from '../src/lib/pdf/focus-presets.js';

function storage() {
  const data = new Map();
  return { getItem: key => data.get(key) ?? null, setItem: (key, value) => data.set(key, value) };
}

test('saved presets retain their box count, order and geometry independently of edits', () => {
  const first = resizeFocusBoxes([], 4);
  const expected = normalizeFocusBoxes(first);
  const second = resizeFocusBoxes(first, 2);
  let presets = addFocusPreset([], '  Văn bản A4  ', first);
  second[0].x = 0.22;
  presets = addFocusPreset(presets, 'Mục lục', second);
  second[0].x = 0.4;

  const local = storage();
  local.setItem('doi-chieu.view.v5', JSON.stringify({ focusBoxes: second }));
  saveFocusPresets(local, presets);
  const reopened = loadFocusPresets(local);
  assert.deepEqual(reopened[1], { name: 'Văn bản A4', boxes: expected });
  assert.equal(reopened[0].boxes.length, 2);
  assert.equal(reopened[0].boxes[0].x, 0.22);
  assert.equal(JSON.parse(local.getItem('doi-chieu.view.v5')).focusBoxes[0].x, 0.4);

  const draft = normalizeFocusBoxes(reopened[1].boxes);
  draft[0].y = 0.5;
  assert.deepEqual(reopened[1].boxes, expected);
  saveFocusPresets(local, reopened.filter(preset => preset.name !== 'Mục lục'));
  assert.deepEqual(loadFocusPresets(local), [reopened[1]]);
});

test('preset names reject duplicates, empty values and names over the input limit', () => {
  const boxes = resizeFocusBoxes([], 1);
  const presets = addFocusPreset([], 'Mẫu', boxes);
  assert.throws(() => addFocusPreset(presets, '  MẪU  ', boxes), /Tên này đã có/);
  assert.throws(() => addFocusPreset(presets, 'Mẫu'.normalize('NFD'), boxes), /Tên này đã có/);
  assert.throws(() => addFocusPreset(presets, ' ', boxes), /Nhập tên/);
  assert.throws(() => addFocusPreset(presets, 'a'.repeat(81), boxes), /80/);
  assert.throws(() => addFocusPreset(presets, 'Trống', []), /ít nhất một/);
});

test('loading filters malformed entries and leaves unsupported stored data readable for recovery', () => {
  const local = storage();
  assert.deepEqual(loadFocusPresets(local), []);
  local.setItem(focusPresetStorageKey, JSON.stringify({ version: 1, presets: [
    null,
    { name: 'Không có ô', boxes: [] },
    { name: 'Mẫu', boxes: [{ x: -1, y: 0.5, width: 10, height: 2 }] },
    { name: 'MẪU', boxes: [{}] }
  ] }));
  assert.deepEqual(loadFocusPresets(local), [{ name: 'Mẫu', boxes: [{ x: 0, y: 0.5, width: 1, height: 0.5 }] }]);
  const original = JSON.stringify({ version: 2, presets: [] });
  local.setItem(focusPresetStorageKey, original);
  assert.throws(() => loadFocusPresets(local), /định dạng/);
  assert.equal(local.getItem(focusPresetStorageKey), original);
});
