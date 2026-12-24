import { tabColorKey } from './tab-color-filter.js';

// Văn bản và logic hiển thị cho tính năng "Chuẩn hóa định dạng mục lục" (mẫu 01-01).
export const CATALOG_COLUMN_WIDTHS = Object.freeze([46, 140, 100, 310, 110, 75, 70]);

/** Phần định dạng giống nhau ở mọi sheet: chỉ giải thích một lần, không lặp lại theo từng sheet. */
export const CATALOG_STANDARD = Object.freeze([
  'Toàn bảng Times New Roman 15, căn giữa, tự ngắt dòng. Mặc định dùng chữ đen tuyền (#000000).',
  'Hàng 1–4 in đậm; gộp ô tiêu đề hàng 1–3; viền mảnh đen từ hàng 4.',
  `Độ rộng cột A–G: ${CATALOG_COLUMN_WIDTHS.join(' / ')} px; chiều cao hàng tự giãn theo nội dung.`,
  'Cột từ B trở đi khóa dạng chữ để không bị tự đổi thành ngày tháng hoặc số.',
]);

const list = (items, max = 12) =>
  items.length > max ? items.slice(0, max).join(', ') + '…' : items.join(', ');

/** Thay đổi riêng của một sheet, ngoài phần định dạng chung. */
export function catalogFormatChanges(r) {
  const lines = [];
  if (r.fixedCount) {
    const cells = r.fixedCells || [];
    const more = r.fixedCount > cells.length && cells.length <= 12 ? '…' : '';
    lines.push(`Ghi lại ${r.fixedCount} ô thành chữ (chống lỗi ngày/số): ${list(cells)}${more}`);
  }
  if (r.clearedNotes) lines.push(`Xóa nội dung ${r.clearedNotes} ô ở cột Ghi chú (G)`);
  if (r.removedRows?.length) lines.push(`Xóa ${r.removedRows.length} hàng trống giữa bảng: hàng ${list(r.removedRows)}`);
  if (r.trimmedRows || r.trimmedCols) lines.push(`Cắt ${r.trimmedRows || 0} hàng và ${r.trimmedCols || 0} cột trống ngoài bảng`);
  if (r.hiddenCols) lines.push(`Ẩn ${r.hiddenCols} cột từ H trở đi (dữ liệu vẫn được giữ)`);
  if (r.shownCols) lines.push(`Hiện lại ${r.shownCols} cột đang ẩn từ H trở đi`);
  if (r.mergedTitleRows?.length) lines.push(`Gộp ô tiêu đề hàng ${r.mergedTitleRows.join(', ')} (A:${r.columnCount === 8 ? 'H' : 'G'})`);
  if (r.unmerged) lines.push(`Bỏ ${r.unmerged} vùng gộp ô sai vị trí`);
  return lines;
}

/** Một dòng tóm tắt đọc được ngay trong danh sách. */
export function catalogFormatBrief(r) {
  const parts = [r.dataRows ? `${r.dataRows} dòng` : 'Chưa có dòng dữ liệu'];
  if (r.fixedCount) parts.push(`${r.fixedCount} ô sửa về chữ`);
  if (r.clearedNotes) parts.push(`xóa ${r.clearedNotes} ghi chú`);
  if (r.removedRows?.length) parts.push(`xóa ${r.removedRows.length} hàng trống`);
  if (r.hiddenCols) parts.push(`ẩn ${r.hiddenCols} cột từ H`);
  if (r.shownCols) parts.push(`hiện lại ${r.shownCols} cột từ H`);
  if (parts.length === 1) parts.push('chỉ chỉnh định dạng');
  return parts.join(' · ');
}

/** ready | warn | skipped | error | pending */
export function resultGroup(result) {
  if (!result) return 'pending';
  if (result.status === 'ok') return result.report?.warnings?.length ? 'warn' : 'ready';
  if (result.status === 'skipped') return 'skipped';
  return result.status === 'cancelled' ? 'pending' : 'error';
}

export function groupCounts(tabs, results) {
  const count = { all: tabs.length, ready: 0, warn: 0, skipped: 0, error: 0, pending: 0 };
  for (const t of tabs) count[resultGroup(results.get(t.id))]++;
  return count;
}

/** Tab được phép chọn; ô tìm kiếm và bộ lọc màu chỉ lọc phần hiển thị nên được truyền riêng. */
export function eligibleTabs(tabs, { digitsOnly = true, skipHidden = false, query = '', tabColors = null } = {}) {
  const q = query.trim().toLocaleLowerCase('vi');
  const colorSet = tabColors == null ? null : new Set([...tabColors].map(tabColorKey));
  return tabs.filter(t => (!digitsOnly || /^\d/.test(t.name)) && (!skipHidden || !t.hidden)
    && (!q || t.name.toLocaleLowerCase('vi').includes(q))
    && (!colorSet || colorSet.has(tabColorKey(t.color))));
}

/** Bấm chọn một tab; giữ Shift để áp dụng cho cả dãy từ lần bấm trước. */
export function toggleTab(chosen, visible, id, on, { shift = false, anchor = '' } = {}) {
  const next = new Set(chosen);
  const b = visible.findIndex(t => t.id === id);
  const a = shift ? visible.findIndex(t => t.id === anchor) : -1;
  const ids = a >= 0 && b >= 0 ? visible.slice(Math.min(a, b), Math.max(a, b) + 1).map(t => t.id) : [id];
  for (const x of ids) if (on) next.add(x); else next.delete(x);
  return next;
}
