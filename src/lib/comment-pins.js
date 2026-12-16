export const COMMENT_PINS_KEY = 'doi-chieu.commentPins.v1';

export function readCommentPins(storage) {
  try {
    const data = JSON.parse(storage.getItem(COMMENT_PINS_KEY) || '[]');
    return new Set(Array.isArray(data) ? data.filter(id => typeof id === 'string' && id) : []);
  } catch { return new Set(); }
}

export function toggleCommentPin(pins, id) {
  const next = new Set(pins);
  if (next.has(id)) next.delete(id); else next.add(id);
  return next;
}

export function pinnedCommentsByCell(comments, pins, sheetId, sheetName) {
  const cells = Object.create(null);
  const name = String(sheetName || '').trim().toLowerCase();
  for (const item of comments || []) {
    if (!pins.has(item.id) || !item.cell) continue;
    const matches = item.sheetId ? item.sheetId === sheetId
      : !!item.sheet && String(item.sheet).trim().toLowerCase() === name;
    if (!matches) continue;
    const cell = String(item.cell).toUpperCase();
    (cells[cell] ||= []).push(item);
  }
  return cells;
}
