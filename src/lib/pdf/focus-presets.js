import { normalizeFocusBoxes } from './focus-boxes.js';

export const focusPresetStorageKey = 'doi-chieu.pdf-focus-presets.v1';
export const MAX_FOCUS_PRESET_NAME = 80;

const nameKey = name => name.normalize('NFC').toLocaleLowerCase('vi');

function normalizePresets(presets) {
  const names = new Set();
  return presets.flatMap(preset => {
    const name = typeof preset?.name === 'string' ? preset.name.trim() : '';
    if (!name || name.length > MAX_FOCUS_PRESET_NAME) return [];
    const key = nameKey(name);
    const boxes = normalizeFocusBoxes(preset.boxes);
    if (names.has(key) || !boxes.length) return [];
    names.add(key);
    return [{ name, boxes }];
  });
}

export function loadFocusPresets(storage) {
  const raw = storage.getItem(focusPresetStorageKey);
  if (raw === null) return [];
  const data = JSON.parse(raw);
  if (data?.version !== 1 || !Array.isArray(data.presets)) {
    throw new Error('Danh sách preset Focus Box không đúng định dạng.');
  }
  return normalizePresets(data.presets);
}

export function saveFocusPresets(storage, presets) {
  storage.setItem(focusPresetStorageKey, JSON.stringify({ version: 1, presets: normalizePresets(presets) }));
}

export function addFocusPreset(presets, value, boxes) {
  const name = value.trim();
  if (!name) throw new Error('Nhập tên preset.');
  if (name.length > MAX_FOCUS_PRESET_NAME) throw new Error(`Tên preset tối đa ${MAX_FOCUS_PRESET_NAME} ký tự.`);
  if (presets.some(preset => nameKey(preset.name) === nameKey(name))) {
    throw new Error('Tên này đã có. Nhập tên khác để lưu bộ Focus Box.');
  }
  const snapshot = normalizeFocusBoxes(boxes);
  if (!snapshot.length) throw new Error('Cần ít nhất một Focus Box để lưu preset.');
  return [{ name, boxes: snapshot }, ...presets];
}
