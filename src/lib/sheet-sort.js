const collator = new Intl.Collator('vi', { numeric: true, sensitivity: 'base' });
const CODE_TAB_PATTERN = /^\s*\d+[A-Za-zÀ-ỹ]?(?:[-.,_/\s]+\d+[A-Za-zÀ-ỹ]?)*(?:\s*\([^)]*\))?\s*$/u;
const NOTE_SUFFIX_PATTERN = /^(.*?)\s*\(([^)]*)\)\s*$/u;
const SEGMENT_TOKEN_PATTERN = /^(\d+)([A-Za-zÀ-ỹ]*)$/u;

/** Determine whether a tab name represents a numbered catalog tab rather than a text tab such as DANH MỤC. */
export function isCatalogCodeTabName(name) {
  return CODE_TAB_PATTERN.test(String(name ?? ''));
}

/** Parse a catalog tab name into comparable numeric+suffix segments and optional trailing note. */
export function parseCatalogTabKey(name) {
  const raw = String(name ?? '').trim();
  if (!isCatalogCodeTabName(raw)) return { isCode: false, tokens: [], note: '', raw };
  let base = raw;
  let note = '';
  const noteMatch = NOTE_SUFFIX_PATTERN.exec(raw);
  if (noteMatch) {
    base = noteMatch[1].trim();
    note = noteMatch[2].trim();
  }
  const parts = base.split(/[-.,_/\s]+/).filter(Boolean);
  const tokens = [];
  for (const part of parts) {
    const parsed = SEGMENT_TOKEN_PATTERN.exec(part);
    if (!parsed) return { isCode: false, tokens: [], note: '', raw };
    tokens.push({ num: Number(parsed[1]), suffix: parsed[2] || '' });
  }
  return { isCode: tokens.length > 0, tokens, note, raw };
}

/** Compare two catalog tab names naturally by numeric segments, letter suffixes, segment depth, and notes. */
export function compareCatalogTabNames(nameA, nameB) {
  const a = parseCatalogTabKey(nameA);
  const b = parseCatalogTabKey(nameB);
  if (!a.isCode || !b.isCode) {
    return collator.compare(String(nameA ?? ''), String(nameB ?? ''));
  }
  const minLen = Math.min(a.tokens.length, b.tokens.length);
  for (let i = 0; i < minLen; i++) {
    const ta = a.tokens[i];
    const tb = b.tokens[i];
    if (ta.num !== tb.num) return ta.num - tb.num;
    if (ta.suffix !== tb.suffix) {
      if (!ta.suffix) return -1;
      if (!tb.suffix) return 1;
      const cmpSuffix = collator.compare(ta.suffix, tb.suffix);
      if (cmpSuffix !== 0) return cmpSuffix;
    }
  }
  if (a.tokens.length !== b.tokens.length) return a.tokens.length - b.tokens.length;
  if (Boolean(a.note) !== Boolean(b.note)) return a.note ? 1 : -1;
  if (a.note !== b.note) {
    const cmpNote = collator.compare(a.note, b.note);
    if (cmpNote !== 0) return cmpNote;
  }
  return a.raw < b.raw ? -1 : a.raw > b.raw ? 1 : 0;
}

/** Sort displayed names naturally, preserving their relative order when names compare equal. */
export function sortedSheetIds(sheets, direction = 'asc') {
  if (!['asc', 'desc'].includes(direction)) throw Error('Thứ tự sắp xếp không hợp lệ.');
  const factor = direction === 'asc' ? 1 : -1;
  return sheets.map((sheet, index) => ({sheet, index}))
    .sort((a, b) => factor * collator.compare(a.sheet.name, b.sheet.name) || a.index - b.index)
    .map(({sheet}) => sheet.id);
}

/**
 * Advanced catalog tab ordering for visible worksheet tabs.
 * Supports ascending/descending natural code sort, reversing current order,
 * and placing non-code text tabs (e.g. DANH MỤC, Tổng hợp) at start, end, or mixed.
 */
export function sortCatalogSheetIds(
  sheets,
  { direction = 'asc', textPlacement = 'start', sortTextTabs = false } = {}
) {
  if (!['asc', 'desc', 'reverse'].includes(direction)) {
    throw Error('Thứ tự sắp xếp không hợp lệ.');
  }
  if (!['start', 'end', 'mixed'].includes(textPlacement)) {
    throw Error('Vị trí tab chữ không hợp lệ.');
  }
  const visible = (Array.isArray(sheets) ? sheets : [])
    .filter(sheet => sheet && sheet.visible !== false && sheet.worksheet !== false);

  if (direction === 'reverse') {
    if (textPlacement === 'mixed') {
      return [...visible].reverse().map(sheet => sheet.id);
    }
    const textTabs = [];
    const codeTabs = [];
    for (const sheet of visible) {
      (isCatalogCodeTabName(sheet.name) ? codeTabs : textTabs).push(sheet);
    }
    codeTabs.reverse();
    const ordered = textPlacement === 'start' ? [...textTabs, ...codeTabs] : [...codeTabs, ...textTabs];
    return ordered.map(sheet => sheet.id);
  }

  const factor = direction === 'asc' ? 1 : -1;
  if (textPlacement === 'mixed') {
    return visible
      .map((sheet, index) => ({ sheet, index }))
      .sort((a, b) => {
        const cmp = compareCatalogTabNames(a.sheet.name, b.sheet.name);
        return cmp !== 0 ? factor * cmp : a.index - b.index;
      })
      .map(({ sheet }) => sheet.id);
  }

  const textItems = [];
  const codeItems = [];
  visible.forEach((sheet, index) => {
    const item = { sheet, index };
    (isCatalogCodeTabName(sheet.name) ? codeItems : textItems).push(item);
  });

  if (sortTextTabs) {
    textItems.sort((a, b) => collator.compare(a.sheet.name, b.sheet.name) || a.index - b.index);
  }
  codeItems.sort((a, b) => {
    const cmp = compareCatalogTabNames(a.sheet.name, b.sheet.name);
    return cmp !== 0 ? factor * cmp : a.index - b.index;
  });

  const combined = textPlacement === 'start'
    ? [...textItems, ...codeItems]
    : [...codeItems, ...textItems];
  return combined.map(({ sheet }) => sheet.id);
}

/** Reorder the visible sheets only; invisible sheets remain in their original slots. */
export function reorderVisibleSheets(sheets, orderedIds) {
  const visible = sheets.filter(sheet => sheet.visible && sheet.worksheet !== false);
  if (!Array.isArray(orderedIds) || orderedIds.length !== visible.length ||
      new Set(orderedIds).size !== visible.length) throw Error('Danh sách tab đã thay đổi. Hãy thử lại.');
  const byId = new Map(visible.map(sheet => [sheet.id, sheet]));
  if (orderedIds.some(id => !byId.has(id))) throw Error('Danh sách tab đã thay đổi. Hãy thử lại.');
  let index = 0;
  return sheets.map(sheet => sheet.visible && sheet.worksheet !== false ? byId.get(orderedIds[index++]) : sheet);
}

/** Each move is from right to left, matching Google Sheets' pre-removal index semantics. */
export function planSheetMoves(from, target) {
  const order = [...from];
  const moves = [];
  if (order.length !== target.length || new Set(order).size !== order.length ||
      new Set(target).size !== target.length || target.some(item => !order.includes(item))) {
    throw Error('Danh sách tab đã thay đổi. Hãy thử lại.');
  }
  for (let index = 0; index < target.length; index++) {
    if (order[index] === target[index]) continue;
    const fromIndex = order.indexOf(target[index], index + 1);
    moves.push({sheetId: target[index].remoteId, index});
    order.splice(index, 0, order.splice(fromIndex, 1)[0]);
  }
  return moves;
}
