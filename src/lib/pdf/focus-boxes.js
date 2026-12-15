export const MAX_FOCUS_BOXES = 99;
const minSize = 0.01;
const clamp = (value, min, max) => Math.min(max, Math.max(min, value));
const finite = (value, fallback) => Number.isFinite(value) ? value : fallback;

export function normalizeFocusBox(box, index = 0) {
  const x = clamp(finite(box?.x, 0.16 + 0.09 * (Math.floor(index / 5) % 3)), 0, 1 - minSize);
  const y = clamp(finite(box?.y, 0.1 + 0.17 * (index % 5)), 0, 1 - minSize);
  const width = clamp(finite(box?.width, 0.68), minSize, 1 - x);
  const height = clamp(finite(box?.height, 0.14), minSize, 1 - y);
  return { x, y, width, height };
}

export function normalizeFocusBoxes(saved) {
  return Array.isArray(saved) ? saved.slice(0, MAX_FOCUS_BOXES).map(normalizeFocusBox) : [];
}

export function resizeFocusBoxes(boxes, count) {
  const length = clamp(Math.trunc(finite(count, boxes.length)), 1, MAX_FOCUS_BOXES);
  return Array.from({ length }, (_, index) => boxes[index] ?? normalizeFocusBox(null, index));
}

export function adjustFocusBox(box, handle, dx, dy) {
  if (handle === 'move') {
    return { ...box, x: clamp(box.x + dx, 0, 1 - box.width), y: clamp(box.y + dy, 0, 1 - box.height) };
  }
  const right = box.x + box.width;
  const bottom = box.y + box.height;
  const x = handle.includes('w') ? clamp(box.x + dx, 0, right - minSize) : box.x;
  const y = handle.includes('n') ? clamp(box.y + dy, 0, bottom - minSize) : box.y;
  const endX = handle.includes('e') ? clamp(right + dx, x + minSize, 1) : right;
  const endY = handle.includes('s') ? clamp(bottom + dy, y + minSize, 1) : bottom;
  return { x, y, width: endX - x, height: endY - y };
}

export function focusPageRect(box, page, surfaceWidth, rotation) {
  const { x, y, width, height } = box;
  const rotated = {
    90: { x: 1 - y - height, y: x, width: height, height: width },
    180: { x: 1 - x - width, y: 1 - y - height, width, height },
    270: { x: y, y: 1 - x - width, width: height, height: width }
  }[rotation] ?? box;
  return {
    x: (surfaceWidth - page.width) / 2 + page.width * rotated.x,
    y: page.y + page.height * rotated.y,
    width: page.width * rotated.width,
    height: page.height * rotated.height
  };
}

export function focusViewportRect(rect, left, top, width, height) {
  const x = clamp((rect.x - left) / width, 0, 1);
  const y = clamp((rect.y - top) / height, 0, 1);
  const right = clamp((rect.x + rect.width - left) / width, 0, 1);
  const bottom = clamp((rect.y + rect.height - top) / height, 0, 1);
  return { x, y, width: right - x, height: bottom - y };
}

export function revealFocusInterval(scroll, viewSize, start, size) {
  const margin = clamp((viewSize - size) / 2, 0, 12);
  if (size > viewSize || start - margin < scroll) return start - margin;
  return Math.max(scroll, start + size + margin - viewSize);
}

export function focusShortcut(prefix, key, count) {
  if (prefix && key === 'Enter') return { number: Number(prefix), pending: '' };
  if (!/^\d$/.test(key)) return null;
  const combined = Number(prefix + key);
  const number = prefix && combined <= count ? combined : Number(key);
  if (number < 1 || number > count) return null;
  return number * 10 <= count ? { number: 0, pending: String(number) } : { number, pending: '' };
}
