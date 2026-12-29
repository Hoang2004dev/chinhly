// Kiểm tra nhanh tên file/tab trước khi đẩy lên Google Sheets.
const MAX_TAB_NAME = 100;

/** Tên tab là tên file bỏ phần mở rộng. */
export function tabNameOf(fileName) {
  return String(fileName || '').normalize('NFC').replace(/\.(?:xlsx|xlsm|xlsb|xls)$/i, '').trim();
}

/** Google không phân biệt hoa thường. Chuẩn hóa dấu tiếng Việt trước khi so sánh. */
export function nameKey(name) {
  return String(name || '').normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();
}

/** Chuẩn hóa kết quả danh sách tab (chấp nhận mảng hoặc object `{ tabs: [...] }`). */
export function normalizeTabList(tabs) {
  if (Array.isArray(tabs)) return tabs;
  if (tabs && Array.isArray(tabs.tabs)) return tabs.tabs;
  return null;
}

/**
 * Phân loại từng file/tab trước khi đẩy lên Google Sheets:
 * status: 'new' đẩy mới | 'exists' đã có tab cùng tên | 'repeat' trùng tên trong lô |
 * 'invalid' tên hoặc định dạng không hợp lệ | 'unknown' chưa kiểm tra với bảng tính đích.
 */
export function classifyFiles(files, tabs) {
  const list = normalizeTabList(tabs);
  const existing = new Map((list || []).map((t) => [nameKey(t.name), t]));
  const seen = new Map();
  return (Array.isArray(files) ? files : []).map((file) => {
    const rawName = file?.name || '';
    const tabName = file?.tabName !== undefined ? String(file.tabName).trim() : tabNameOf(rawName);
    const key = nameKey(tabName);
    const as = (status, reason = '') => ({ ...file, tabName, status, reason });
    if (file?.checkExt !== false && /\.(?:xls|xlsb)$/i.test(rawName)) {
      return as('invalid', 'Định dạng cũ (.xls/.xlsb). Hãy mở bằng Excel và lưu thành .xlsx.');
    }
    if (!key) return as('invalid', 'Tên tab trống.');
    if ([...tabName].length > MAX_TAB_NAME) {
      return as('invalid', 'Tên tab dài quá 100 ký tự nên không hợp lệ trên Google Sheets.');
    }
    const tab = existing.get(key);
    if (tab) {
      return as('exists', 'Google Sheets đã có tab “' + tab.name + '”' + (tab.hidden ? ' (đang ẩn)' : '') + '.');
    }
    if (seen.has(key)) {
      return as('repeat', 'Trùng tên tab với “' + seen.get(key) + '” trong danh sách chọn.');
    }
    seen.set(key, rawName || tabName);
    return as(list ? 'new' : 'unknown');
  });
}

/** Các file từ fromId đến toId, gồm cả hai đầu; tự đảo nếu chọn ngược. */
export function filesInRange(files, fromId, toId) {
  const list = Array.isArray(files) ? files : [];
  const a = list.findIndex((f) => f.id === fromId);
  const b = list.findIndex((f) => f.id === toId);
  return a < 0 || b < 0 ? [] : list.slice(Math.min(a, b), Math.max(a, b) + 1);
}
