import { compareNatural, has, parseCell, props, recordName } from './sheet-ops.js';

export function cleanName(name, remove = '', normalize = true) {
  let out = String(name ?? '');
  if (remove) out = out.replaceAll(remove, '');
  if (normalize) {
    out = out.trim().split(/\s+/).filter(Boolean).join(' ');
    out = out.replace(/(?<=\d)\s*[-–—−]\s*(?=\d)/g, '-');
    out = out.replace(/(?<=\d)\s*[, .]\s*(?=\d)/g, m => (m.includes(',') || m.includes('.') ? '.' : ' '));
  }
  return out.trim();
}

export function tabColor(tab) {
  const style = tab?.tabColorStyle || {};
  const rgb = style.rgbColor ?? tab?.tabColor;
  if (rgb === undefined || rgb === null) return style.themeColor ?? null;
  const hex = ['red', 'green', 'blue']
    .map(ch => Math.round((rgb[ch] || 0) * 255).toString(16).padStart(2, '0').toUpperCase())
    .join('');
  return '#' + hex;
}

const COLOR_NAMES = {
  '#000000': 'Đen',
  '#FFFFFF': 'Trắng',
  '#FF0000': 'Đỏ',
  '#FF9900': 'Cam',
  '#FFFF00': 'Vàng',
  '#00FF00': 'Xanh lá',
  '#00FFFF': 'Xanh ngọc',
  '#0000FF': 'Xanh dương',
  '#9900FF': 'Tím',
  '#FF00FF': 'Hồng tím',
  '#808080': 'Xám',
};

export function tabColorLabel(color) {
  if (color === null || color === undefined) return 'Không màu';
  return COLOR_NAMES[color] || (String(color).startsWith('#') ? color : `Chủ đề ${color}`);
}

export function tabStatistics(tabs) {
  const colors = new Map();
  const numbers = new Set();
  for (const tab of tabs) {
    const c = tabColor(tab);
    colors.set(c, (colors.get(c) || 0) + 1);
    const match = /^(?:[0-9]+\s*[-–—−]\s*)?([0-9]+)$/.exec(String(tab.title || '').trim());
    if (match) {
      const n = Number(match[1]);
      if (n > 0) numbers.add(n);
    }
  }
  const missing = [];
  let last = 0;
  for (const n of [...numbers].sort((a, b) => a - b)) {
    if (n > last + 1) missing.push([last + 1, n - 1]);
    last = n;
  }
  return { colors, last, missing };
}

export function tabsInScope(tabs, scope, selectedIds) {
  if (scope === 'Tab đã chọn') {
    return tabs.filter(tab => selectedIds.has(String(tab.sheetId)));
  }
  if (scope === 'Tab hồ sơ dạng số') {
    return tabs.filter(tab => recordName(tab.title));
  }
  return [...tabs];
}

export function checkTitle(name) {
  const text = String(name ?? '');
  if (!text.trim() || text.length > 100 || /[\[\]:*?/\\]/.test(text) || /[\x00-\x1f]/.test(text)) {
    throw Error(`Tên sheet không hợp lệ: ${JSON.stringify(text)}`);
  }
  return text;
}

export function planRenames(tabs, changes) {
  const current = new Map(tabs.map(p => [p.sheetId, p.title]));
  for (const id of changes.keys()) {
    if (!current.has(id)) throw Error('Sheet đã biến mất.');
  }
  const filtered = new Map();
  for (const [id, name] of changes.entries()) {
    if (name !== current.get(id)) {
      filtered.set(id, checkTitle(name));
    }
  }
  const finalNames = [...current.entries()].map(([id, name]) => (filtered.get(id) ?? name).toLowerCase());
  if (new Set(finalNames).size !== finalNames.length) {
    throw Error('Tên đích trùng nhau hoặc trùng sheet khác. Không đổi tên nào.');
  }
  const token = () => (globalThis.crypto?.randomUUID?.() || Math.random().toString(16).slice(2)).replaceAll('-', '');
  const stage1 = [...filtered.keys()].map(id => props(id, 'title', { title: '__ESM_' + token() }));
  const stage2 = [...filtered.entries()].map(([id, name]) => props(id, 'title', { title: name }));
  return [...stage1, ...stage2];
}

export function lastRow(rows, exclude = null) {
  let max = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i] || [];
    if (r.some((v, j) => j !== exclude && has(v))) {
      max = i + 1;
    }
  }
  return max;
}

export function countRows(rows) {
  return Math.max(0, lastRow(rows) - 4);
}

export function sequenceRequest(p, rows, start) {
  const [r, c] = parseCell(start);
  const end = lastRow(rows, c);
  if (c >= p.gridProperties.columnCount) throw Error(`${p.title}: cột STT ngoài lưới.`);
  if (end <= r) return null;
  const rowList = [];
  for (let i = 1; i <= end - r; i++) {
    rowList.push({ values: [{ userEnteredValue: { numberValue: i } }] });
  }
  return {
    updateCells: {
      start: { sheetId: p.sheetId, rowIndex: r, columnIndex: c },
      rows: rowList,
      fields: 'userEnteredValue',
    },
  };
}

export function rangeTabs(tabs, start, end) {
  const ordered = [...tabs].sort((a, b) => compareNatural(a.title, b.title));
  const names = ordered.map(p => p.title);
  const a = names.indexOf(start);
  const b = names.indexOf(end);
  if (a < 0 || b < 0) throw Error('Tên hồ sơ đầu/cuối phải tồn tại.');
  if (a > b) throw Error('Khoảng hồ sơ bị đảo.');
  return ordered.slice(a, b + 1);
}
