import { tabColorKey, tabColorName } from './tab-color-filter.js';
import { DUPLEX_FILTERS, colorType, normalizeColor } from './duplex-print.js';

/** Các màu tab hay dùng để đổi nhanh trong 1 lần bấm. */
export const QUICK_TAB_COLORS = Object.freeze([
  { hex: '#000000', label: 'Đen (Đã xong)' },
  { hex: '#FF0000', label: 'Đỏ' },
  { hex: '#FFC000', label: 'Vàng' },
  { hex: '#00B050', label: 'Xanh lá' },
  { hex: '#0070C0', label: 'Xanh dương' },
  { hex: '#ED7D31', label: 'Cam' },
  { hex: '#7030A0', label: 'Tím' },
  { hex: '#7F7F7F', label: 'Xám' },
  { hex: '', label: 'Bỏ màu' },
]);

const FAMILY_META = new Map(DUPLEX_FILTERS.map((f) => [f.value, f]));

/** Chuẩn hóa mã màu đích: '' để bỏ màu, hoặc '#RRGGBB' viết hoa. */
export function normalizeTargetColor(color) {
  const c = normalizeColor(color);
  if (!c) return '';
  if (!/^#[\dA-F]{6}$/.test(c)) throw Error('Màu tab không hợp lệ.');
  return c;
}

/** So sánh chính xác màu tab lưu trữ với màu đích (rỗng và #FFFFFF là khác nhau khi xóa màu trắng tường minh). */
export function sameStoredTabColor(currentColor, targetColor) {
  return normalizeColor(currentColor) === normalizeColor(targetColor);
}

/** Tên hiển thị ngắn gọn cho một mã màu đích ('' -> 'Không màu'). */
export function targetColorLabel(color) {
  const norm = normalizeColor(color);
  if (!norm) return 'Bỏ màu (không màu)';
  const key = tabColorKey(norm);
  if (!key) return `Trắng (${norm})`;
  return `${tabColorName(key)} (${norm})`;
}

/**
 * Thống kê màu tab hiện có trong danh sách sheet theo cả mã hex chính xác
 * và nhóm sắc độ (để hỗ trợ gộp nhiều sắc độ cùng màu như #FF0000 + #EA4335).
 */
export function summarizeSourceColors(tabs) {
  const list = Array.isArray(tabs) ? tabs : [];
  const exactMap = new Map();
  const familyMap = new Map();
  let uncoloredCount = 0;

  for (const tab of list) {
    const key = tabColorKey(tab?.color);
    if (!key) {
      uncoloredCount++;
      continue;
    }
    let exact = exactMap.get(key);
    if (!exact) {
      exact = { key, color: key, name: tabColorName(key), count: 0 };
      exactMap.set(key, exact);
    }
    exact.count++;

    const family = colorType(key);
    let fam = familyMap.get(family);
    if (!fam) {
      const meta = FAMILY_META.get(family);
      fam = {
        family,
        label: meta?.label || tabColorName(key),
        dot: meta?.dot && meta.dot !== 'transparent' ? meta.dot : key,
        count: 0,
        shades: new Set(),
      };
      familyMap.set(family, fam);
    }
    fam.count++;
    fam.shades.add(key);
  }

  const exact = [...exactMap.values()].sort(
    (a, b) => b.count - a.count || a.key.localeCompare(b.key)
  );
  const families = [...familyMap.values()]
    .map((f) => ({
      family: f.family,
      label: f.label,
      dot: f.shades.size === 1 ? [...f.shades][0] : f.dot,
      count: f.count,
      shades: [...f.shades].sort(),
    }))
    .sort((a, b) => b.count - a.count || a.label.localeCompare(b.label, 'vi'));

  const hasMultipleShades = families.some((f) => f.shades.length > 1);
  return {
    total: list.length,
    uncoloredCount,
    coloredCount: list.length - uncoloredCount,
    exact,
    families,
    hasMultipleShades,
  };
}

/**
 * Lọc danh sách tab theo bộ lọc màu nguồn:
 * 'all' | 'uncolored' | 'colored' | 'color:#RRGGBB' | 'family:<colorType>'
 */
export function filterTabsBySource(tabs, sourceFilter = 'all', query = '') {
  const list = Array.isArray(tabs) ? tabs : [];
  const q = String(query || '').trim().toLocaleLowerCase('vi');
  let out = list;
  if (sourceFilter === 'uncolored') {
    out = list.filter((t) => !tabColorKey(t?.color));
  } else if (sourceFilter === 'colored') {
    out = list.filter((t) => Boolean(tabColorKey(t?.color)));
  } else if (typeof sourceFilter === 'string' && sourceFilter.startsWith('color:')) {
    const target = tabColorKey(sourceFilter.slice(6));
    out = list.filter((t) => tabColorKey(t?.color) === target);
  } else if (typeof sourceFilter === 'string' && sourceFilter.startsWith('family:')) {
    const fam = sourceFilter.slice(7);
    out = list.filter((t) => Boolean(tabColorKey(t?.color)) && colorType(t?.color) === fam);
  }
  if (!q) return out;
  return out.filter((t) => String(t?.name || '').toLocaleLowerCase('vi').includes(q));
}

/** Chọn màu đích mặc định hợp lý khác với màu nguồn vừa chọn. */
export function defaultTargetForSource(sourceFilter) {
  if (sourceFilter === 'color:#000000' || sourceFilter === 'family:black') return '';
  return '#000000';
}

/**
 * Lập kế hoạch đổi màu cho tập tab đã chọn, giữ nguyên thứ tự trong bảng tính.
 * Tách riêng các tab thực sự cần đổi màu và các tab đã đúng màu đích.
 */
export function planTabColorUpdate(tabs, selectedIds, targetColor) {
  const target = normalizeTargetColor(targetColor);
  const selectedSet = selectedIds instanceof Set ? selectedIds : new Set(selectedIds || []);
  const selected = [];
  const toChange = [];
  const alreadyTarget = [];

  for (const tab of tabs || []) {
    if (!selectedSet.has(tab.id)) continue;
    selected.push(tab);
    if (sameStoredTabColor(tab.color, target)) {
      alreadyTarget.push(tab);
    } else {
      toChange.push(tab);
    }
  }

  return {
    targetColor: target,
    selected,
    toChange,
    alreadyTarget,
    items: toChange.map((t) => ({
      id: t.id,
      name: t.name,
      color: normalizeColor(t.color),
    })),
  };
}

/** Tạo thông báo kết quả rõ ràng sau khi áp dụng đổi màu đồng loạt. */
export function formatBatchTabColorResult(result, targetColor, { local = false } = {}) {
  const updated = result?.updated || [];
  const unchanged = result?.unchanged || [];
  const kept = result?.kept || [];
  const skipped = result?.skipped || [];
  const target = normalizeColor(targetColor);
  const lines = [];

  if (updated.length) {
    const action = target
      ? `Đã đổi màu ${updated.length} tab sang ${targetColorLabel(target)}.`
      : `Đã bỏ màu ${updated.length} tab.`;
    const hint = local ? ' Nhấn Ctrl+S để lưu tệp Excel (Ctrl+Z để hoàn tác).' : '';
    lines.push(action + hint);
  } else if (!kept.length && !skipped.length) {
    lines.push('Không có tab nào cần đổi màu.');
  }

  if (unchanged.length) {
    lines.push(`${unchanged.length} tab đã ở đúng màu đích nên được giữ nguyên.`);
  }
  if (kept.length) {
    lines.push(`Giữ nguyên vì màu tab đã thay đổi trước khi áp dụng: ${kept.join(', ')}.`);
  }
  if (skipped.length) {
    lines.push(`Bỏ qua vì tab đã đổi tên hoặc bị xóa: ${skipped.join(', ')}.`);
  }
  return lines;
}
